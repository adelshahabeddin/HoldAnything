Attribute VB_Name = "mod_Inbound_EDI_Providers_manipulation"
Function Skip_Name_Logic()

If flgSkipNames = "Y" Then
    mainQry = "TRUNCATE TABLE " & STRCLIENT_CODE & ".dbo.NoName_EDI_Providers"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    If Len(spErr) > 0 Then GoTo SP_SQL_Error

    '***********************************************
    ' to blank the 82_NPI numbers when we skip names
    mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET [82_NPI]=NULL"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    If Len(spErr) > 0 Then GoTo SP_SQL_Error
    '***********************************************

    mainQry = "INSERT into " & STRCLIENT_CODE & ".dbo.NoName_EDI_Providers SELECT * from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    If Len(spErr) > 0 Then GoTo SP_SQL_Error

    mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET [82_last_org]=NULL," & _
        "[82_first]=NULL,[82_middle]=NULL, [82_prefix]=NULL, [82_suffix]=NULL," & _
        "[PRV_degree]=NULL, [82_Type]=2 WHERE [85_Type]=2"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    If Len(spErr) > 0 Then GoTo SP_SQL_Error

    mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET [82_last_org]=[85_last_org]," & _
        "[82_first]=[85_first],[82_middle]=[85_middle], [82_prefix]=[85_prefix], [82_suffix]=[85_suffix]," & _
        "[PRV_degree]=NULL, [82_Type]=1 WHERE [85_Type]=1"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    If Len(spErr) > 0 Then GoTo SP_SQL_Error
'End If

'Error handling
WriteToClaims_Error:
    End If

SP_SQL_Error:
    x = MsgBox(spErr & vbCrLf & vbCrLf & "Whatcha wanna do?  Choose OK to continue to next file and CANCEL to end the program.", vbOKCancel, "Houston, we have a problem... ERROR")
    mainQry = "if exists (select * from tempdb..sysobjects where name = '##ReProcess') drop table ##ReProcess"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    spErr = ""
    If x = 1 Then GoTo WriteToClaims_Error

End Function
Function KeyCompClient(strClientDB As String, strInKey As String, strFac As String, strAddrs1 As String, strZip As String, strTin As String, strPerc As Double, SQLconn As ADODB.Connection) As String
    '20170630 - from Danny
    'Key Comparison for flag driven Client flag set, nonEBMS for now.
    Dim cmdKeyComp As New ADODB.Command
    
    With cmdKeyComp
        .ActiveConnection = SQLconn
        .CommandType = adCmdStoredProc
        .CommandTimeout = 0

        .CommandText = "ASP_Client_Key_Compare_Master"
        
        .Parameters.Append .CreateParameter("@ClientDB", adVarChar, adParamInput, 100, strClientDB)
        .Parameters.Append .CreateParameter("@InKey", adVarChar, adParamInput, 100, strInKey)
        .Parameters.Append .CreateParameter("@FacName", adVarChar, adParamInput, 100, strFac)
        .Parameters.Append .CreateParameter("@Addrs1", adVarChar, adParamInput, 50, strAddrs1)
        .Parameters.Append .CreateParameter("@Zip", adVarChar, adParamInput, 10, strZip)
        .Parameters.Append .CreateParameter("@TIN", adVarChar, adParamInput, 11, strTin)
        .Parameters.Append .CreateParameter("@Perc", adDecimal, adParamInput, 5, strPerc)
        .Parameters("@Perc").NumericScale = 2
        .Parameters("@Perc").Precision = 5
        .Parameters.Append .CreateParameter("@Res", adVarChar, adParamOutput, 100)
        .Execute
    End With
    KeyCompClient = cmdKeyComp.Parameters("@Res").Value
End Function
Function KeyComp(strInKey As String, strFac As String, strAddrs1 As String, strZip As String, strTin As String, strPerc As Double, SQLconn As ADODB.Connection) As String
    '20161209 - from Danny
    'Key Comparison for EBMS
    Dim cmdKeyComp As New ADODB.Command
    
    With cmdKeyComp
        .ActiveConnection = SQLconn
        .CommandType = adCmdStoredProc
        .CommandTimeout = 0
        If UCase(STRCLIENT_CODE) = "EBMS_TEST" Then
            .CommandText = "ASP_EBMS_Test_Key_Compare"
        Else
            .CommandText = "ASP_EBMS_Key_Compare"
        End If
        .Parameters.Append .CreateParameter("@InKey", adVarChar, adParamInput, 100, strInKey)
        .Parameters.Append .CreateParameter("@FacName", adVarChar, adParamInput, 100, strFac)
        .Parameters.Append .CreateParameter("@Addrs1", adVarChar, adParamInput, 50, strAddrs1)
        .Parameters.Append .CreateParameter("@Zip", adVarChar, adParamInput, 10, strZip)
        .Parameters.Append .CreateParameter("@TIN", adVarChar, adParamInput, 11, strTin)
        .Parameters.Append .CreateParameter("@Perc", adDecimal, adParamInput, 5, strPerc)
        .Parameters("@Perc").NumericScale = 2
        .Parameters("@Perc").Precision = 5
        .Parameters.Append .CreateParameter("@Res", adVarChar, adParamOutput, 100)
        .Execute
    End With
    KeyComp = cmdKeyComp.Parameters("@Res").Value
End Function


Function Keywords_on_Inbound()

'20140813 - djs - made new stored procedure to handle predetermined middle intials
'x = ExecuteSP("Keyword2_Client" & "'" & strDB & "'", spErr)
x = ExecuteSP("Keyword2_Client_new" & "'" & strDB & "'", spErr)
'If x = 2 Then GoTo SP_SQL_Error

'20141008 - if we just wiped out our bad 82_name then we need the 85 NPI instead of the 82.
'20141017 - but not if ACS158
If UCase(STRCLIENT_CODE) = "ACS158" Then
'nothing
Else
    mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET [82_NPI] = '' WHERE (len(ltrim(rtrim([82_First]))) = 0 or [82_First] is null)"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
End If '20141017
'20141008 - end

'20120530
If x = 2 Then 'we need an error message
'GoTo SP_SQL_Error
    x = MsgBox(spErr & vbCrLf & vbCrLf & "Whatcha wanna do?  Choose OK to continue to next file and CANCEL to end the program.", vbOKCancel, "Houston, we have a problem... ERROR")
    mainQry = "if exists (select * from tempdb..sysobjects where name = '##ReProcess') drop table ##ReProcess"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    spErr = ""
End If
'end 20120530

End Function
Function Office_to_name()

'x = ExecuteSP("Keyword2_Client" & "'" & strDB & "'", spErr)
'If x = 2 Then GoTo SP_SQL_Error

If flgSkipNames <> "Y" Then

'20181205 - we need to make a special VBA notation
If flgClient_Export_Format = "VBA" Then

    mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET [82_entity_id_code] = '111' WHERE [82_entity_id_code] = '' and [85_Type] = 1 and len(ltrim(rtrim(isnull([82_First],space(0))))) > 0 "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If

    mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET [82_Type] = [85_Type], [82_Last_org] = [85_Last_org], [82_First]= [85_First], [82_Middle] = [85_Middle], [82_Suffix] = [85_Prefix], [PRV_Degree] = [85_Suffix] WHERE (([85_Type] = 1) and ((len(ltrim(rtrim(isnull([82_First],space(0)))))=0) or (len(ltrim(rtrim(isnull([82_Last_org],space(0)))))=0))) "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    

    '20130110 - end

'    mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET [82_last_org] = [85_last_org] " & _
        "[82_first] + case len([82_middle]) when 0 then space(0) else space(1) + [82_middle] end + " & _
        "case len([82_last_org]) when 0 then space(0) else space(1) + [82_last_org] end + " & _
        "case len([82_suffix]) when 0 then space(0) else space(1) + [82_suffix] end + " & _
        "case len([prv_degree]) when 0 then space(0) else space(1) + [prv_degree] end " & _
        "WHERE [85_Type]=1"
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
''    If Len(spErr) > 0 Then GoTo SP_SQL_Error

'    mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET [82_last_org]=NULL," & _
        "[82_first]=NULL,[82_middle]=NULL, [82_prefix]=NULL, [82_suffix]=NULL," & _
        "[PRV_degree]=NULL WHERE [85_Type]=1"
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
''    If Len(spErr) > 0 Then GoTo SP_SQL_Error
End If


End Function
Function Parsing_Routines()

Dim rscol, rsmodal, x, nRows
Dim rscol1, rsmodal1
Dim z, Y, i, k As Integer
Dim SQL As String
Dim str(), strN()
Dim strF()
Dim BLI_Key()
Dim str1
Dim ipos As Integer
Dim sTokens() As String
Dim strBli_Key()
Dim strFacName, strFacIni As String
Dim lngloop As Long


'Updates Zp4_Zip columns from 85_Zip columns,PRV_Degree from 82_Suffix column.
x = ExecuteSP("ParsingStep1" & "'" & strDB & "'", spErr)

'20160920 - O D logic
SQL = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set prv_degree = 'OD', [82_Last_org] = left([82_Last_org], len([82_Last_org]) - 4)  where right([82_Last_org],4) = ' O D' and (prv_degree is null or len(rtrim(ltrim(prv_degree))) = 0)"
  x = ExecuteSQL2(SQL, spErr, sqlRow)
  
SQL = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set prv_degree = 'MD', [82_Last_org] = left([82_Last_org], len([82_Last_org]) - 4)  where right([82_Last_org],4) = ' M D' and (prv_degree is null or len(rtrim(ltrim(prv_degree))) = 0)"
  x = ExecuteSQL2(SQL, spErr, sqlRow)
  
SQL = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set prv_degree = 'RN', [82_Last_org] = left([82_Last_org], len([82_Last_org]) - 4)  where right([82_Last_org],4) = ' R N' and (prv_degree is null or len(rtrim(ltrim(prv_degree))) = 0)"
  x = ExecuteSQL2(SQL, spErr, sqlRow)
  
SQL = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set prv_degree = 'MS', [82_Last_org] = left([82_Last_org], len([82_Last_org]) - 4)  where right([82_Last_org],4) = ' M S' and (prv_degree is null or len(rtrim(ltrim(prv_degree))) = 0)"
  x = ExecuteSQL2(SQL, spErr, sqlRow)
  
SQL = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set prv_degree = 'PT', [82_Last_org] = left([82_Last_org], len([82_Last_org]) - 4)  where right([82_Last_org],4) = ' P T' and (prv_degree is null or len(rtrim(ltrim(prv_degree))) = 0)"
  x = ExecuteSQL2(SQL, spErr, sqlRow)
  
SQL = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set prv_degree = 'DC', [82_Last_org] = left([82_Last_org], len([82_Last_org]) - 4)  where right([82_Last_org],4) = ' D C' and (prv_degree is null or len(rtrim(ltrim(prv_degree))) = 0)"
  x = ExecuteSQL2(SQL, spErr, sqlRow)
  
SQL = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set prv_degree = 'DO', [82_Last_org] = left([82_Last_org], len([82_Last_org]) - 4)  where right([82_Last_org],4) = ' D O' and (prv_degree is null or len(rtrim(ltrim(prv_degree))) = 0)"
  x = ExecuteSQL2(SQL, spErr, sqlRow)
  
SQL = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set prv_degree = 'PHD', [82_Last_org] = left([82_Last_org], len([82_Last_org]) - 6)  where right([82_Last_org],6) = ' P H D' and (prv_degree is null or len(rtrim(ltrim(prv_degree))) = 0)"
  x = ExecuteSQL2(SQL, spErr, sqlRow)
  
SQL = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set prv_degree = 'LPN', [82_Last_org] = left([82_Last_org], len([82_Last_org]) - 6)  where right([82_Last_org],6) = ' L P N' and (prv_degree is null or len(rtrim(ltrim(prv_degree))) = 0)"
  x = ExecuteSQL2(SQL, spErr, sqlRow)

SQL = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set prv_degree = 'DDS', [82_Last_org] = left([82_Last_org], len([82_Last_org]) - 6)  where right([82_Last_org],6) = ' D D S' and (prv_degree is null or len(rtrim(ltrim(prv_degree))) = 0)"
  x = ExecuteSQL2(SQL, spErr, sqlRow)
  
SQL = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set prv_degree = 'DMD', [82_Last_org] = left([82_Last_org], len([82_Last_org]) - 6)  where right([82_Last_org],6) = ' D M D' and (prv_degree is null or len(rtrim(ltrim(prv_degree))) = 0)"
  x = ExecuteSQL2(SQL, spErr, sqlRow)
'20160920 - end

SQL = "SELECT DISTINCT [82_Last_org], BLI_Key From " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers WHERE ([82_Type] = N'1') ORDER BY BLI_Key "
x = ExecuteSQL(SQL, rscol, rsmodal)


If x = 0 Then
On Error GoTo First_If
nRows = UBound(rscol, 2)
On Error GoTo 0
For i = 0 To nRows
    ReDim str(i)
    ReDim BLI_Key(i)

    str(i) = Trim(rscol(0, i))

    sTokens = Split(str(i))
    BLI_Key(i) = Trim(rscol(1, i))
    For lngloop = LBound(sTokens) To UBound(sTokens)

        If UCase(sTokens(lngloop)) = "JR" Or UCase(sTokens(lngloop)) = "SR" Or UCase(sTokens(lngloop)) = "II" Or UCase(sTokens(lngloop)) = "III" Or UCase(sTokens(lngloop)) = "IV" Then
            SQL = "update a set [82_Suffix] = " & "'" & UCase(sTokens(lngloop)) & "'" & " from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a Where a.BLI_Key = " & BLI_Key(i)
            x = ExecuteSQL2(SQL, spErr, sqlRow)
        Else
            SQL = "Select Incoming_Degree from Degree_Table a where a.Incoming_Degree = " & "'" & UCase(sTokens(lngloop)) & "'"
            k = ExecuteSQL(SQL, rscol1, rsmodal1)
            '20171024 - we do not want to do this if our last name = degree.
            If LTrim(RTrim(UCase(sTokens(lngloop)))) = Left(str(i), Len(LTrim(RTrim(UCase(sTokens(lngloop)))))) Then
            'Stop
            k = 1
            End If
            If k = 0 Then
                SQL = "update a set [PRV_Degree] = " & "'" & UCase(sTokens(lngloop)) & "'" & " from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a Where a.BLI_Key = " & BLI_Key(i)
                x = ExecuteSQL2(SQL, spErr, sqlRow)
            Else
            '20171024 - added the trim around the statement
                strFacName = Trim(strFacName & " " & UCase(sTokens(lngloop)))
            End If
        End If
    Next
        SQL = "Update a Set a.[82_Last_Org] = " & "'" & Trim(strFacName) & "'" & " from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a Where a.Bli_Key= " & "'" & Trim(BLI_Key(i)) & "'"
            k = ExecuteSQL2(SQL, spErr, sqlRow)
            strFacName = ""
Next i
End If
First_If:
On Error GoTo 0
' Validate the suffix field, and remove suffixes and "MD" degree from
' first and last names
x = ExecuteSP("ParsingStep2" & "'" & strDB & "'", spErr)
'Validating the PRV_Degree field aganist the Degree table
'Updating the PRV Degree field with outgoing degree from table degree  Updates the PRV_Degree column in the Inbound_EDI_Providers table.
'It places a null value in the PRV_Degree field when matching records on the
'Degree_Table table have an Incoming_Degree column value of null.  Update the PRV
'Degree field from the Inbound_EDI_Providers table with outgoing degree from the
'Degree Table.
x = ExecuteSP("ParsingStep3" & "'" & strDB & "'", spErr)
'step 5
'  Modifies the 82 and 85 name columns in the Inbound_EDI_Providers table depending on
'name and type values.  The procedure contains 5 steps 82 name columns are set to spaces when 82_first value equals ‘ ’ or ‘Unknown’.
'82_First and 82_Last_Org columns are set to the corresponding 85 field values when  85_Type = 1 and 82_Type = 2.
'85_Llast_Org  column is set to the values of = 82_First + 82_Middle + 82_LastOrg + PRV_Degree when 85_Type=1.
'85_Last_org column is set to the values of = 82_First + 82_Last_org + PRV_Degree when 85_Type=1 and 82middle = N.
'85_Last_org column is set to the values of = 82_First + 82_Last_org + PRV_Degree when 85_Last_org  = ‘ ‘ or Unknown

'20140918 - need to keep the 85_last_org as a last name if it's for RetePay
If flgRetePay_Export = "Y" Then
    SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET [Sub_Name] = [85_Last_Org]"
    x = ExecuteSQL2(SQL, spErr, sqlRow)
End If
'20140918 - end

'20140929 - need if statement
If UCase(STRCLIENT_CODE) = "ACS158" Then
    '20140929 - changed the stored procedure to mimic the ParsingStep5 that is in ACS prog.
    x = ExecuteSP("ParsingStep5_ACS158" & "'" & strDB & "'", spErr)
Else
    '20130110 - djs adjustment made to ParsingStep5 to keep the value of the NM1*85 data in the 85_last_org.
    x = ExecuteSP("ParsingStep5" & "'" & strDB & "'", spErr)
End If

'checking to see the words "INC, LLC, LTD" in the 85_last_org if 85_Type = 2 on 7/28/04 by Raju
'20100505 - DJS Fix error before it happens.
    SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET [85_Last_Org] = '' WHERE [85_Last_Org] is null"
    x = ExecuteSQL2(SQL, spErr, sqlRow)

'20140918 - need to keep the 85_last_org as a last name if it's for RetePay
If flgRetePay_Export = "Y" Then
    SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET [Sub_Name] = '' WHERE [85_first] is null or ltrim(rtrim([85_first])) = '' "
    x = ExecuteSQL2(SQL, spErr, sqlRow)
End If
'20140918 - end

    SQL = "SELECT Bli_Key, [85_Last_Org] FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers WHERE ([85_Type] = 2)"
    k = ExecuteSQL(SQL, rscol, rsmodal)
If k = 0 Then
On Error GoTo Second_If
    nRows = UBound(rscol, 2)
On Error GoTo 0
    ReDim strN(nRows)
        ReDim strBli_Key(nRows)
    For i = 0 To nRows
        strBli_Key(i) = Trim(rscol(0, i))

        strN(i) = Replace(Trim(rscol(1, i)), ".", "")

        strN(i) = Replace(strN(i), ",", " ")
        sTokens = Split(strN(i))
        For lngloop = LBound(sTokens) To UBound(sTokens)

            If UCase(sTokens(lngloop)) = "LTD" Or UCase(sTokens(lngloop)) = "INC" Or UCase(sTokens(lngloop)) = "PC" Or UCase(sTokens(lngloop)) = "LLC" Or UCase(sTokens(lngloop)) = "P C" Then
                k = k
            Else
                strFacName = strFacName & " " & UCase(sTokens(lngloop))
            End If

        Next
        SQL = "Update a Set a.[85_Last_Org] = " & "'" & Trim(strFacName) & "'" & " from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a Where a.Bli_Key= " & "'" & Trim(strBli_Key(i)) & "'"
        k = ExecuteSQL2(SQL, spErr, sqlRow)
        strFacName = ""
    Next
End If
Second_If:
On Error GoTo 0
'x = ExecuteSP("ParsingStepLast_Client" & "'" & strDB & "'", spErr)
' 20120606 - we are going to convert to regular code.
' From Stored Procedure "ParsingStepLast"
'-- PROCEDURE INFO..:
'--   Description...:  Modifies the 82 _First and 82_Middle columns in the Inbound_EDI_Providers table.
'--                    It reformats the 82 first and middle name columns by extracting the first name
'--                    and middle initial from records whose 82_Middle field is blank.
'but what does this mean, where is it referenced?
'set a.[82_First] = surehit.dbo.Validate_fieldfirst(Rtrim(Ltrim(@str_82_First)))
'done see Validate_fieldfirst anywhere

'trimming names - just incase...
SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
          "SET [82_middle] = RTRIM(Ltrim([82_middle])), " & _
          "[82_first] = RTRIM(Ltrim([82_first])), " & _
          "[82_last_org] = RTRIM(Ltrim([82_last_org])), " & _
          "[85_middle] = RTRIM(Ltrim([85_middle])), " & _
          "[85_first] = RTRIM(Ltrim([85_first])), " & _
          "[85_last_org] = RTRIM(Ltrim([85_last_org])) "
x = ExecuteSQL2(SQL, spErr, sqlRow)

'20140318 - had to put len > 3 in there to avoid potential bombing.
'20140304 - djs - we were having a problem with the following:
'DR CECIL becoming first = DR, MI = CECIL, we need to check to see if we have DR in front.
        SQL = "Update a Set a.[82_First] = right(a.[82_first], len(a.[82_first]) - 3) from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a where left(a.[82_First],3) = 'DR ' and len(a.[82_First]) > 3 "
        k = ExecuteSQL2(SQL, spErr, sqlRow)
'20140304

    '20140812 - commenting out
    'this would set the the 82_middle init to the value after a space in the first name
    'and would then set first name to value before the space
    'instead, we will use the popup screen like we do for ACS for all clients, which will give us the option to
    'make an automated change to parse out the middle names from the first names.
    'SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
          "SET [82_middle] = substring([82_first], charindex(' ',[82_first])+1, len([82_first])), " & _
          "[82_first] = left([82_first], charindex(' ',[82_first])-1) " & _
          "WHERE ([82_first] like '% %') and ([82_middle] is null or [82_middle] = '' or [82_middle] = ' ') "
    'x = ExecuteSQL2(SQL, spErr, sqlRow)


'20120322/20121012 - djs - have issue with some files - making correction here
SQL = "Update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set [82_last_org] = left([82_last_org],(len([82_last_org])) - 2), prv_degree = 'DDS' where [82_last_org] like '% S' and prv_degree = 'MD'"
k = ExecuteSQL2(SQL, spErr, sqlRow)

SQL = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers Set [82_first] = Right([82_first], (Len([82_first])) - 3) where [82_first] like 'DR %'"
k = ExecuteSQL2(SQL, spErr, sqlRow)

'20150623 (20150624) - comment this out, undoing all that we'd been working for by auto parsing.
'SQL = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers Set [82_first] = left([82_first], (Len([82_first])) - 1) where [82_first] like '% ' and Len([82_first]) > 1"
'k = ExecuteSQL2(SQL, spErr, sqlRow)
'20150623 (20150624) end comment out.


'20120322/20121012 - end djs


'20140812 - added this to show window for setting first/last/middle names.
'20140205 - need a table that shows the names if we have a space
'need to look at Table_first_name before we hit this.

'20140813 - dont do this here, doing earlier, preserving the middle initial if it exists.
    'SQL = "UPDATE a Set a.[82_First] = b.[outbound_First_Name], a.[82_Middle] = b.[outbound_middle_init] " & _
          "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
          "INNER JOIN surehit.dbo.Table_First_Name b ON a.[82_First] = b.[Inbound_First_Name] "
    'k = ExecuteSQL2(SQL, spErr, sqlRow)
    SQL = "UPDATE a Set a.[82_First] = b.[outbound_First_Name], a.[82_Middle] = b.[outbound_middle_init] " & _
          "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
          "INNER JOIN surehit.dbo.Table_First_Name b ON a.[82_First] = b.[Inbound_First_Name] " & _
          "where len(ltrim(rtrim((b.[Outbound_Middle_Init])))) > 0 " & _
          "and len(ltrim(rtrim((a.[82_middle])))) = 0 "
    k = ExecuteSQL2(SQL, spErr, sqlRow)

'20180919 - we need to set the 82_NPI when we have a name and the 85_type is 1 and no 82_NPI
'20181205 - we need to make a special VBA notation
    mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET [82_NPI]= [NPI] " & _
        "  " & _
        "  " & _
        "  " & _
        "  " & _
        "WHERE len(ltrim(rtrim([82_last_org]))) > 0 and " & _
        "len(ltrim(rtrim([82_NPI]))) = 0 and " & _
        "[85_type] = '1' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    'Stop
'20180919 - end

'20150623 (20150624) - we dont want to drop a part of the name if we already have middle init.
'so commenting this out.
'    SQL = "UPDATE a Set a.[82_First] = b.[outbound_First_Name] " & _
          "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
          "INNER JOIN surehit.dbo.Table_First_Name b ON a.[82_First] = b.[Inbound_First_Name] " & _
          "where len(ltrim(rtrim((a.[82_middle])))) > 0 "
'    k = ExecuteSQL2(SQL, spErr, sqlRow)

        SQL = "Select COUNT(a.[82_First]) from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
              "where a.[82_First] like '% %' "
        k = ExecuteSQL2(SQL, spErr, sqlRow)
        If sqlRow > 0 Then

        mainQry = "Drop TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_First_Name] "
            x = ExecuteSQL(mainQry, rscol, rsmodal)
'20180515 - we are going to try to create it w/o the null constraints
'            mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_First_Name]( " & _
                "[Office] [nvarchar](50) NULL, " & _
                "[Inbound_Last_Name] [nvarchar](50) NULL, " & _
                "[Inbound_First_Name] [nvarchar](50) NULL, " & _
                "[Inbound_Middle_Init] [nvarchar](50) NULL, " & _
                "[OutBound_First_Name] [nvarchar](50) NULL, " & _
                "[OutBound_Middle_Init] [nvarchar](50) NULL, " & _
                "[AddDate] [datetime] NULL CONSTRAINT [DF_Table_First_Name_AddDate]  DEFAULT (getdate())) "
                
'20180526 - we are going to put more fields
        mainQry = "Drop TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_First_Name2] "
            x = ExecuteSQL(mainQry, rscol, rsmodal)
            mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_First_Name2]( " & _
                "[Office] [nvarchar](50) NULL, " & _
                "[Inbound_Last_Name] [nvarchar](50) NULL, " & _
                "[Inbound_First_Name] [nvarchar](50) NULL, " & _
                "[Inbound_Middle_Init] [nvarchar](50) NULL, " & _
                "[Inbound_Suffix] [nvarchar](50) NULL, " & _
                "[Inbound_Degree] [nvarchar](50) NULL, " & _
                "[NPI] [nvarchar](50) NULL, " & _
                "[Outbound_Last_Name] [nvarchar](50) NULL, " & _
                "[OutBound_First_Name] [nvarchar](50) NULL, " & _
                "[OutBound_Middle_Init] [nvarchar](50) NULL, " & _
                "[Outbound_Suffix] [nvarchar](50) NULL, " & _
                "[Outbound_Degree] [nvarchar](50) NULL, " & _
                "[AddDate] [datetime] NULL CONSTRAINT [DF_Table_First_Name2_AddDate]  DEFAULT (getdate())) "

            x = ExecuteSQL(mainQry, rscol, rsmodal)
 
            mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_First_Name]( " & _
                "[Office] [nvarchar](50) NULL, " & _
                "[Inbound_Last_Name] [nvarchar](50) NULL, " & _
                "[Inbound_First_Name] [nvarchar](50) NULL, " & _
                "[Inbound_Middle_Init] [nvarchar](50) NULL, " & _
                "[OutBound_First_Name] [nvarchar](50) NOT NULL CONSTRAINT [DF_Temp_Table_First_Name_OutBound_First_Name]  DEFAULT (space((0))), " & _
                "[OutBound_Middle_Init] [nvarchar](50) NOT NULL CONSTRAINT [DF_Temp_Table_First_Name_OutBound_Middle_Init]  DEFAULT (space((0))), " & _
                "[AddDate] [datetime] NULL CONSTRAINT [DF_Table_First_Name1_AddDate]  DEFAULT (getdate()), " & _
                "[82_NPI] [varchar](10) NULL ) "

            x = ExecuteSQL(mainQry, rscol, rsmodal)

        '20180527 - maybe we should check to see if its been okay'd from Table_Full_Name_Xref
        '2018622 - adding [82_NPI] to the "on"
        '20180624 was "left outer join"
        'strQuery = "Insert into " & STRCLIENT_CODE & ".[dbo].[Temp_Table_First_Name2] " & _
        " (office, inbound_last_name, inbound_first_name, inbound_middle_init, inbound_suffix, inbound_degree, NPI, " & _
        "outbound_last_name, Outbound_First_Name, outbound_middle_init, outbound_suffix, outbound_degree) " & _
        "SELECT DISTINCT a.[85_last_org] as office, a.[82_last_org] as inbound_last_name, a.[82_First] as Inbound_First_Name, a.[82_Middle] as Inbound_Middle_Init, a.[82_Suffix] as Inbound_Suffix, a.[PRV_Degree] as Inbound_Degree, a.[82_NPI] as NPI, " & _
        " ' ' as OutBound_Last_Name, ' ' as OutBound_First_Name, ' ' as OutBound_Middle_Init, ' ' as OutBound_Suffix, ' ' as OutBound_Degree " & _
        "  " & _
        "from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
        "left outer JOIN surehit.dbo.Table_Full_Name_Xref " & _
        "ON a.[82_First] = Inbound_first_name and a.[82_last_org] = Inbound_last_name and a.[82_NPI] = NPI " & _
        "where a.[82_First] like '% %' " & _
        " "
        
        '20180625 - changed it to only give us the records that did not match.
        strQuery = "Insert into " & STRCLIENT_CODE & ".[dbo].[Temp_Table_First_Name2] " & _
        " (office, inbound_last_name, inbound_first_name, inbound_middle_init, inbound_suffix, inbound_degree, NPI, " & _
        " outbound_last_name, Outbound_First_Name, outbound_middle_init, outbound_suffix, outbound_degree) " & _
        " SELECT DISTINCT a.[85_last_org] as office, a.[82_last_org] as inbound_last_name, a.[82_First] as Inbound_First_Name, " & _
        " a.[82_Middle] as Inbound_Middle_Init, a.[82_Suffix] as Inbound_Suffix, a.[PRV_Degree] as Inbound_Degree, " & _
        " a.[82_NPI] as [82_NPI],  ' ' as OutBound_Last_Name, ' ' as OutBound_First_Name, ' ' as OutBound_Middle_Init, " & _
        " ' ' as OutBound_Suffix, ' ' as OutBound_Degree   from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
        " JOIN surehit.dbo.Table_Full_Name_Xref ON " & _
        " a.[82_First] <> Inbound_first_name and " & _
        " a.[82_last_org] <> Inbound_last_name and " & _
        " a.[82_NPI] <> Table_Full_Name_Xref.[82_NPI] " & _
        " where a.[82_First] like '% %' "
        
        x = ExecuteSQL2(strQuery, spErr, sqlRow)
        
        'this imports to temp_table_first_name from inbound_edi_providers
        'but what are we doing with it?
        strQuery = "Insert into " & STRCLIENT_CODE & ".[dbo].[Temp_Table_First_Name] " & _
        " (Inbound_First_Name, OutBound_First_Name, Inbound_Middle_Init, outbound_Middle_init, office, inbound_last_name, [82_NPI] ) " & _
        "SELECT DISTINCT a.[82_First] as Inbound_First_Name, ' ' as OutBound_First_Name, " & _
        "a.[82_Middle] as Inbound_Middle_Init, ' ' as OutBound_Middle_Init, [85_last_org] as office, [82_last_org] as inbound_last_name, [82_NPI] as [82_NPI] " & _
        "from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
        "LEFT OUTER JOIN surehit.dbo.table_first_name " & _
        "ON a.[82_First] = Inbound_first_name  " & _
        "where a.[82_First] like '% %' " & _
        "AND Inbound_first_name IS NULL "
        x = ExecuteSQL2(strQuery, spErr, sqlRow)

        'strQuery = "Insert into " & STRCLIENT_CODE & ".[dbo].[Temp_Table_First_Name] " & _
        " (Inbound_First_Name, OutBound_First_Name, Inbound_Middle_Init, outbound_Middle_init, office, inbound_last_name ) " & _
        "SELECT DISTINCT a.[82_First] as Inbound_First_Name, ' ' as OutBound_First_Name, " & _
        "a.[82_Middle] as Inbound_Middle_Init, ' ' as OutBound_Middle_Init, [85_last_org] as office, [82_last_org] as inbound_last_name " & _
        "from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
        "where a.[82_First] like '% %' and " & _
        "a.[82_First] not in (select Inbound_first_name from surehit.dbo.table_first_name) "
'x = ExecuteSQL2(strQuery, spErr, sqlRow)

'20140211
strQuery = "update " & STRCLIENT_CODE & ".[dbo].[Temp_Table_First_Name] set Inbound_First_Name = ltrim(rtrim(Inbound_First_Name)) "
x = ExecuteSQL2(strQuery, spErr, sqlRow)

'20150623 - added where we do not have a MI already.
strQuery = "update " & STRCLIENT_CODE & ".[dbo].[Temp_Table_First_Name] " & _
           "set outbound_Middle_init = right(Inbound_First_Name, CHARINDEX(' ', REVERSE(LTRIM(RTRIM(Inbound_First_Name))))), " & _
           "OutBound_First_Name = left(Inbound_First_Name, len(Inbound_First_Name) - CHARINDEX(' ', REVERSE(LTRIM(RTRIM(Inbound_First_Name))), 1)) " & _
           "where ltrim(rtrim(inbound_middle_init)) = '' "
x = ExecuteSQL2(strQuery, spErr, sqlRow)

'20150623 - still populate with the same first and middles if the middle already exists.
strQuery = "update " & STRCLIENT_CODE & ".[dbo].[Temp_Table_First_Name] " & _
           "set outbound_Middle_init = ltrim(rtrim(inbound_middle_init)), " & _
           "OutBound_First_Name = ltrim(rtrim(inBound_First_Name)) " & _
           "where ltrim(rtrim(inbound_middle_init)) <> '' "
x = ExecuteSQL2(strQuery, spErr, sqlRow)

strQuery = "update " & STRCLIENT_CODE & ".[dbo].[Temp_Table_First_Name] set outbound_Middle_init = ltrim(rtrim(outbound_Middle_init)), " & _
           "OutBound_First_Name = ltrim(rtrim(OutBound_First_Name)) "
x = ExecuteSQL2(strQuery, spErr, sqlRow)

'mainQry = "update " & STRCLIENT_CODE & ".dbo.luminx1 " & _
          "set addr2 = ltrim(rtrim(right(addr1, CHARINDEX(' ', REVERSE(LTRIM(RTRIM(Addr1))))) + ' ' + rtrim(ltrim(Addr2)))), " & _
          "addr1 = left(Addr1, len(addr1) - CHARINDEX(' ', REVERSE(LTRIM(RTRIM(Addr1))), 1)) " & _
          "where len(addr1) > 26 "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20140211 - end

'20140211 - check for zero size:

'20140813 - we dont always want to show the form if there are no names with a space so...
If sqlRow = 0 Then
Else

'20180525 - instead of this form, we will show the last/first/middle/degree form
'where the first doesnt match npi first and the first has spaces

'Stop
'this form doenst hvae any operations available
'frmFullNameSpaceInFirst.Show 1
'Stop

'        frmTwoWordFirst.Show 1
End If
'20140813 - end the if/else statement.

'20140211 - end

            mainQry = "Drop TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_First_Name] "
            x = ExecuteSQL(mainQry, rscol, rsmodal)

          '20140813 - djs comment out - doing this now based on table, and retainging the original middle init
          'SQL = "UPDATE a Set a.[82_First] = b.[outbound_First_Name], a.[82_Middle] = b.[outbound_middle_init] " & _
          "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
          "INNER JOIN surehit.dbo.Table_First_Name b ON a.[82_First] = b.[Inbound_First_Name] "
          'k = ExecuteSQL2(SQL, spErr, sqlRow)
          SQL = "UPDATE a Set a.[82_First] = b.[outbound_First_Name], a.[82_Middle] = b.[outbound_middle_init] " & _
          "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
          "INNER JOIN surehit.dbo.Table_First_Name b ON a.[82_First] = b.[Inbound_First_Name] " & _
          "where len(ltrim(rtrim((b.[Outbound_Middle_Init])))) > 0 " & _
          "and len(ltrim(rtrim((a.[82_middle])))) = 0 "
          k = ExecuteSQL2(SQL, spErr, sqlRow)

          SQL = "UPDATE a Set a.[82_First] = b.[outbound_First_Name] " & _
          "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
          "INNER JOIN surehit.dbo.Table_First_Name b ON a.[82_First] = b.[Inbound_First_Name] " & _
          "where len(ltrim(rtrim((a.[82_middle])))) > 0 "
          k = ExecuteSQL2(SQL, spErr, sqlRow)
          '20140813 - end

        End If
'20140812 - end



'   If last name is like V Smith, then remove the V and move it to middle name.
'   This is done for last names except when the letter before the space is O, as
'   in O Connor or O Shea
' 20120607:  NOTE:  this moves (or deletes if MI is populated)
' the single char regardless if MI is populated... is that what we want?
' this is the way it has been.
x = ExecuteSP("ParsingStepLast2" & "'" & strDB & "'", spErr)

'Procedure ends on 7/28/04 by Raju

'20130719 - djs - for JP Farley
'20130719 - we were doing this too early for JPFarley - only gots the last name...
'20130715 - DJS - for WLT / VBA
If flgClient_Export_Format = "VBA" Or flgClient_Export_Format = "WLT" Then

    mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "SET [85_Last_org] = [FA_Last_org] " & _
    "where ([85_Addr1] = [FA_Addr1]) and ([85_Last_org] is null) or ([85_Last_org]  ='')"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20130719 - doing this too early for JPFarley - only gets the last name...
    mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "SET [FA_Last_org] = [85_Last_org] " & _
    "where ([FA_Addr1] = [85_Addr1]) and ([FA_Last_org] is null) or ([FA_Last_org]  ='')"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If
'20130715 - end DJS - for WLT / VBA
'20130719 - end


Parsing_Routines_Exit:
    Exit Function

Parsing_Routines_Error:
    x = Error_Message("Parsing Routines Failed")
    GoTo Parsing_Routines_Exit

End Function
Function BlankMissingInfoAddresses()
Dim rscol, rsmodal, x, nRows
Dim z, Y, i, k As Integer
Dim SQL As String
'20121207
    SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
          "SET [ZP4_Addr1_Fa] = '', [ZP4_City_Fa] = '', [ZP4_State_Fa] = '', [ZP4_zip_Fa] = '', [ZP4_zip4_Fa] = '', " & _
          "[ZP4_county_Fa] = '', [ZP4_leftovers_Fa] = '', [ZP4_DPVConfirm_Fa] = '', [ZP4_Errors_Fa] = '' " & _
          "WHERE [ZP4_Addr1_Fa] is null or [ZP4_Addr1_Fa] = '' or [ZP4_Addr1_Fa] = ' '"
    x = ExecuteSQL2(SQL, spErr, sqlRow)

    SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
          "SET [ZP4_Addr1] = '',[ZP4_City] = '', [ZP4_State] = '', [ZP4_zip] = '', [ZP4_zip4] = '', " & _
          "[ZP4_county] = '', [ZP4_leftovers] = '', [ZP4_DPVConfirm] = '', [ZP4_Addr2] = '', [ZP4_Errors] = '' " & _
          "WHERE [ZP4_Addr1] is null or [ZP4_Addr1] = '' or [ZP4_Addr1] = ' '"
    x = ExecuteSQL2(SQL, spErr, sqlRow)

    If Len(spErr) > 0 Then
        If InStr(1, UCase(spErr), "DUPLICATE") = 0 Then
                x = Error_Message("BlankMissingInfoAddresses() Failed")
                x = MsgBox(spErr & vbCrLf & vbCrLf & "Whatcha wanna do?  Choose OK to continue to next file and CANCEL to end the program.", vbOKCancel, "Houston, we have a problem... ERROR")
                mainQry = "if exists (select * from tempdb..sysobjects where name = '##ReProcess') drop table ##ReProcess"
                x = ExecuteSQL2(mainQry, spErr, sqlRow)
        Else
            spErr = ""
        End If

    End If
End Function
Function Inbound_Reverse_Names()

    Dim bigSQL, smallSQL As String
    Dim dbs() As String
    Dim rscol, rsmodal, x
    Dim i, ii As Integer

    bigSQL = "select [last],[first],isnull(max([ID]),space(0)),isnull(max(q.bli_id),space(0)),isnull(facility,space(0)) From " & _
    "((select i.[82_last_org] 'last', i.[82_first] 'first', p.bli_id 'ID', i.[85_last_org] 'Facility' " & _
    "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers i JOIN " & STRCLIENT_CODE & ".dbo.Edi_Providers p ON " & _
    "i.[82_last_org]= p.[82_first] AND i.[82_first]=p.[82_last_org]) "

    smallSQL = "SELECT Client_EDB FROM Client WHERE Client_Code = '" & STRCLIENT_CODE & "'"
    x = ExecuteSQL(smallSQL, rscol, rsmodal)
    If x = "0" And Not IsNull(rscol(0, 0)) Then
        dbs = Split(Trim(rscol(0, 0)), ",")
        i = 0
        ii = 0
        i = UBound(dbs)
        While i >= 0
            bigSQL = bigSQL & "union (select i.[82_last_org] 'last', i.[82_first] 'first', p.prv_prov_id 'ID', i.[85_last_org] 'Facility' " & _
                "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers i JOIN externaldbs.dbo." & dbs(i) & " p ON " & _
                "i.[82_last_org]= p.[prv_first_name] AND i.[82_first]=p.[prv_last_name]) "
            i = i - 1
        Wend
    End If
        bigSQL = bigSQL & ") as g " & _
            "left join " & STRCLIENT_CODE & ".dbo.Edi_Providers q ON [last]= q.[82_last_org] AND [first]=q.[82_first] " & _
            "Where Len(IsNull([Last], Space(0))) > 0 " & _
            "group by [first],[last],facility " & _
            "order by [first],[last],facility"
rsReversal.Open bigSQL, shConn, adOpenStatic, adLockOptimistic

If rsReversal.RecordCount > 0 Then
    frmReversal.Show 1
End If
rsReversal.Close
End Function
Function ShowKeywords_NoMatchGOVTIN()

Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
Dim temp_results_GOV_Values As New ADODB.Recordset
If npConn.State = adStateOpen Then npConn.Close
Call GOVNPI_Conn
            
            
LetsStartItOver:
'third
'20181018 - looks like we have our table, why re-create?
            mainQry = "Drop TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Inbound_No_GOVNPI_Match] "
            x = ExecuteSQL(mainQry, rscol, rsmodal)

'20180627 - we need to create the same way as before
'            mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Inbound_No_GOVNPI_Match]( " & _
                "[BLI_Key] [bigint] NOT NULL, " & _
                "[82_NPI] [varchar](20) NULL, " & _
                "[85_Last_Org] [varchar] (50) NULL, " & _
                "PRV_Last_Name [varchar] (50) NULL, " & _
                "PRV_First_Name [varchar] (50) NULL, " & _
                "PRV_Middle_Name [varchar] (50) NULL, " & _
                "PRV_SUffix [varchar] (50) NULL, " & _
                "PRV_Degree [varchar] (10) NULL, " & _
                "GOV_PRV_Last_name   [varchar] (35) NULL, " & _
                "GOV_PRV_First_Name  [varchar] (20) NULL, " & _
                "GOV_PRV_Middle_Name [varchar] (20) NULL, " & _
                "GOV_PRV_Prefix  [varchar] (5) NULL, " & _
                "GOV_PRV_Suffix  [varchar] (5) NULL, " & _
                "GOV_PRV_Credential  [varchar] (20) NULL) "
                
            mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Inbound_No_GOVNPI_Match]( " & _
                "[BLI_Key] [bigint] NOT NULL, " & _
                "[82_NPI] [varchar](20) NULL, " & _
                "[85_Last_Org] [varchar] (50) NULL, " & _
                "PRV_Last_Name [varchar] (50) NULL, " & _
                "PRV_First_Name [varchar] (50) NULL, " & _
                "PRV_Middle_Name [varchar] (50) NULL, " & _
                "PRV_SUffix [varchar] (50) NULL, " & _
                "PRV_Degree [varchar] (10) NULL, " & _
                "GOV_PRV_Last_name   [varchar] (35) NULL, " & _
                "GOV_PRV_First_Name  [varchar] (20) NULL, " & _
                "GOV_PRV_Middle_Name [varchar] (20) NULL, " & _
                "GOV_PRV_Prefix  [varchar] (5) NULL, " & _
                "GOV_PRV_Suffix  [varchar] (5) NULL, " & _
                "GOV_PRV_Credential  [varchar] (20) NULL, " & _
                "Always_Allow [varchar] (1) NOT NULL)   "
                
            x = ExecuteSQL(mainQry, rscol, rsmodal)
            mainQry = "Drop TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Inbound_GOVNPI_Match] "
            x = ExecuteSQL(mainQry, rscol, rsmodal)
            mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Inbound_GOVNPI_Match]( " & _
                "[BLI_Key] [bigint] NOT NULL, " & _
                "[82_NPI] [varchar](20) NULL, " & _
                "[85_Last_Org] [varchar] (50) NULL, " & _
                "PRV_Last_Name [varchar] (50) NULL, " & _
                "PRV_First_Name [varchar] (50) NULL, " & _
                "PRV_Middle_Name [varchar] (50) NULL, " & _
                "PRV_SUffix [varchar] (50) NULL, " & _
                "PRV_Degree [varchar] (10) NULL, " & _
                "GOV_PRV_Last_name   [varchar] (35) NULL, " & _
                "GOV_PRV_First_Name  [varchar] (20) NULL, " & _
                "GOV_PRV_Middle_Name [varchar] (20) NULL, " & _
                "GOV_PRV_Prefix  [varchar] (5) NULL, " & _
                "GOV_PRV_Suffix  [varchar] (5) NULL, " & _
                "GOV_PRV_Credential  [varchar] (20) NULL) "
                '[BLI_Key] [bigint] IDENTITY(1,1) NOT NULL,
            x = ExecuteSQL(mainQry, rscol, rsmodal)

If GOVTIN.State = adStateOpen Then GOVTIN.Close
'from gov we will use:
'PRV_Last_name, PRV_First_Name, PRV_Middle_Name, PRV_Suffix, PRV_Credential
mainQry = "select isnull([82_Last_Org],space(0)),isnull([82_First],space(0)),isnull([82_NPI],space(0)), isnull(bli_key,space(0)), isnull([82_middle],space(0)), isnull([82_suffix],space(0)), isnull(prv_degree,space(0)), isnull([85_last_org],space(0)), " & _
          "isnull([zp4_state],space(0)), isnull([zp4_city],space(0)),isnull([zp4_state_fa],space(0)), isnull([zp4_city_fa],space(0))" & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close

mainQry = "select Gov_NPI.dbo.Government_NPI.NPI, Gov_NPI.dbo.Government_NPI.prv_last_name, Gov_NPI.dbo.Government_NPI.prv_first_name, Gov_NPI.dbo.Government_NPI.prv_middle_name, Gov_NPI.dbo.Government_NPI.prv_suffix, Gov_NPI.dbo.Government_NPI.prv_credential " & _
          "from gov_npi.dbo.government_npi " & _
          "where " & _
          "Gov_NPI.dbo.Government_NPI.prv_first_name = '" & GOVTIN(1) & "' and " & _
          "Gov_NPI.dbo.Government_NPI.[prv_last_name] = '" & GOVTIN(0) & "' and " & _
          "gov_npi.dbo.government_npi.npi = '" & GOVTIN(2) & "' "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic

'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

SQL = "Insert into " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_GOVNPI_Match (BLI_Key, [82_NPI]) " & _
      "select '" & GOVTIN(3) & "', '" & GOVTIN(2) & "'   "
'      "select '" & GOVTIN(3) & "', '" & GOVTIN(2) & "' where ltrim(rtrim('" & GOVTIN(2) & "')) <> ''  "
      
      x = ExecuteSQL2(SQL, spErr, sqlRow)
      
Else
'we dont want to populate where we didnt match, since we want offices and renderings to show.
'20180607 - we did not match on npi and name, so lets get results of just the npi
If temp_results_GOV_Values.State = adStateOpen Then temp_results_GOV_Values.Close

'20190708
'if we have a blank office, we want to check to see if either of the city/state match
If Len(Replace(GOVTIN(7), "'", "")) = 0 Then
mainQry = "select Gov_NPI.dbo.Government_NPI.NPI, Gov_NPI.dbo.Government_NPI.prv_last_name, Gov_NPI.dbo.Government_NPI.prv_first_name, Gov_NPI.dbo.Government_NPI.prv_middle_name, Gov_NPI.dbo.Government_NPI.prv_suffix, Gov_NPI.dbo.Government_NPI.prv_credential, " & _
          "prv_mailing_city, prv_mailing_state, prv_location_city, prv_location_state " & _
          "from gov_npi.dbo.government_npi " & _
          "where " & _
          "  " & _
          "  " & _
          "gov_npi.dbo.government_npi.npi = '" & GOVTIN(2) & "' and " & _
          "((gov_npi.dbo.prv_mailing_city = '" & GOVTIN(9) & "' and gov_npi.dbo.prv_mailing_state = '" & GOVTIN(8) & "') or " & _
          "(gov_npi.dbo.prv_location_city = '" & GOVTIN(11) & "' and gov_npi.dbo.prv_location_state = '" & GOVTIN(10) & "'))"
Else

mainQry = "select Gov_NPI.dbo.Government_NPI.NPI, Gov_NPI.dbo.Government_NPI.prv_last_name, Gov_NPI.dbo.Government_NPI.prv_first_name, Gov_NPI.dbo.Government_NPI.prv_middle_name, Gov_NPI.dbo.Government_NPI.prv_suffix, Gov_NPI.dbo.Government_NPI.prv_credential, " & _
          "prv_mailing_city, prv_mailing_state, prv_location_city, prv_location_state " & _
          "from gov_npi.dbo.government_npi " & _
          "where " & _
          "  " & _
          "  " & _
          "gov_npi.dbo.government_npi.npi = '" & GOVTIN(2) & "' "
'20190708 - was this, now we will gather the city and zip
'mainQry = "select Gov_NPI.dbo.Government_NPI.NPI, Gov_NPI.dbo.Government_NPI.prv_last_name, Gov_NPI.dbo.Government_NPI.prv_first_name, Gov_NPI.dbo.Government_NPI.prv_middle_name, Gov_NPI.dbo.Government_NPI.prv_suffix, Gov_NPI.dbo.Government_NPI.prv_credential " & _
          "from gov_npi.dbo.government_npi " & _
          "where " & _
          "  " & _
          "  " & _
          "gov_npi.dbo.government_npi.npi = '" & GOVTIN(2) & "' "

'20190708 - end if
End If

temp_results_GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic

'20190708 - we need to delete where our office was blank, and we did not match to the mail/location city/state
'Stop
'SQL = "delete From " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match From " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match join " & _
      " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers i on " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.bli_key = .bli_key " & _
      "WHERE (BLI_Key not IN ( " & _
      "SELECT MIN(BLI_Key) AS bli_key " & _
      "FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match AS Temp_Table_Inbound_No_GOVNPI_Match_1 " & _
      "GROUP BY [82_npi], prv_last_name, prv_first_name  )) "
'x = ExecuteSQL2(SQL, spErr, sqlRow)
'Stop
'20190708 - end.

If Not temp_results_GOV_Values.EOF Then
'If GOV_Values(1) Is Null Or GOV_Values(1) = "" Then
'updated from temp_results_GOV_Values(5) to Replace(Replace(temp_results_GOV_Values(5), "'", ""), "-", "")
'that will replace the dash and the hypen
    SQL = "Insert into " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match ([85_last_Org],[BLI_Key],[82_NPI], PRV_Last_Name, PRV_First_Name, PRV_Middle_Name , PRV_SUffix ,PRV_Degree ,  GOV_PRV_Last_name, GOV_PRV_First_Name  , GOV_PRV_Middle_Name ,  GOV_PRV_Prefix ,  GOV_PRV_Suffix,  GOV_PRV_Credential, Always_Allow) " & _
      "select '" & Replace(GOVTIN(7), "'", "") & "' , '" & GOVTIN(3) & "', '" & GOVTIN(2) & "' , '" & Replace(GOVTIN(0), "'", "") & "', '" & Replace(GOVTIN(1), "'", "") & "', '" & Replace(GOVTIN(4), "'", "") & "', '" & GOVTIN(5) & "', '" & GOVTIN(6) & "' , '" & Replace(temp_results_GOV_Values(1), "'", "") & "', '" & Replace(temp_results_GOV_Values(2), "'", "") & "', '" & Replace(temp_results_GOV_Values(3), "'", "") & "', '',  '" & temp_results_GOV_Values(4) & "', '" & Replace(Replace(Replace(temp_results_GOV_Values(5), "'", ""), "-", ""), ".", "") & "', ''       "
'      "select '" & GOVTIN(7) & "' , '" & GOVTIN(3) & "', '" & GOVTIN(2) & "' , '" & GOVTIN(0) & "', '" & GOVTIN(1) & "', '" & GOVTIN(4) & "', '" & GOVTIN(5) & "', '" & GOVTIN(6) & "' , '" & temp_results_GOV_Values(1) & "', '" & temp_results_GOV_Values(2) & "', '" & temp_results_GOV_Values(3) & "', '',  '" & temp_results_GOV_Values(4) & "', '" & temp_results_GOV_Values(5) & "', ''       "
'      "select '" & Replace(GOVTIN(7), "'", "") & "' , '" & GOVTIN(3) & "', '" & GOVTIN(2) & "' , '" & Replace(GOVTIN(0), "'", "") & "', '" & Replace(GOVTIN(1), "'", "") & "', '" & Replace(GOVTIN(4), "'", "") & "', '" & GOVTIN(5) & "', '" & GOVTIN(6) & "' , '" & Replace(temp_results_GOV_Values(1), "'", "") & "', '" & Replace(temp_results_GOV_Values(2), "'", "") & "', '" & Replace(temp_results_GOV_Values(3), "'", "") & "', '',  '" & temp_results_GOV_Values(4) & "', '" & temp_results_GOV_Values(5) & "', ''       "

'      "select '" & GOVTIN(7) & "' , '" & GOVTIN(3) & "', '" & GOVTIN(2) & "' , '" & GOVTIN(0) & "', '" & GOVTIN(1) & "', '" & GOVTIN(4) & "', , '" & GOVTIN(5) & "', , '" & GOVTIN(6) & "' , '', '', '', '', , '', ''       "
'      "select '" & GOVTIN(3) & "', '" & GOVTIN(2) & "' where ltrim(rtrim('" & GOVTIN(2) & "')) <> ''  "
      x = ExecuteSQL2(SQL, spErr, sqlRow)
Else
'we need to replace any apostrophe with blanks in office and names Replace(strTemp, "'", "")
    SQL = "Insert into " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match ([85_last_Org],[BLI_Key],[82_NPI], PRV_Last_Name, PRV_First_Name, PRV_Middle_Name , PRV_SUffix ,PRV_Degree ,  GOV_PRV_Last_name, GOV_PRV_First_Name  , GOV_PRV_Middle_Name ,  GOV_PRV_Prefix ,  GOV_PRV_Suffix,  GOV_PRV_Credential, Always_Allow) " & _
      "select '" & Replace(GOVTIN(7), "'", "") & "' , '" & GOVTIN(3) & "', '" & GOVTIN(2) & "' , '" & Replace(GOVTIN(0), "'", "") & "', '" & Replace(GOVTIN(1), "'", "") & "', '" & Replace(GOVTIN(4), "'", "") & "', '" & GOVTIN(5) & "', '" & GOVTIN(6) & "' , '', '', '', '' , '', '', ''       "
'     "select '" & Replace(GOVTIN(7), "'", "") & "' , '" & GOVTIN(3) & "', '" & GOVTIN(2) & "' , '" & Replace(GOVTIN(0), "'", "") & "', '" & Replace(GOVTIN(1), "'", "") & "', '" & Replace(GOVTIN(4), "'", "") & "', '" & GOVTIN(5) & "', '" & GOVTIN(6) & "' , '', '', '', '' , '', '', ''       "
'      "select '" & GOVTIN(7) & "' , '" & GOVTIN(3) & "', '" & GOVTIN(2) & "' , '" & GOVTIN(0) & "', '" & GOVTIN(1) & "', '" & GOVTIN(4) & "', '" & GOVTIN(5) & "', '" & GOVTIN(6) & "' , '', '', '', '' , '', '', ''       "

'      "select '" & GOVTIN(7) & "' , '" & GOVTIN(3) & "', '" & GOVTIN(2) & "' , '" & GOVTIN(0) & "', '" & GOVTIN(1) & "', '" & GOVTIN(4) & "', , '" & GOVTIN(5) & "', , '" & GOVTIN(6) & "' , '" & GOV_Values(1) & "', '" & GOV_Values(2) & "', '" & GOV_Values(3) & "', '', , '" & GOV_Values(4) & "', '" & GOV_Values(5) & "'       "
'      "select '" & GOVTIN(3) & "', '" & GOVTIN(2) & "' where ltrim(rtrim('" & GOVTIN(2) & "')) <> ''  "
      x = ExecuteSQL2(SQL, spErr, sqlRow)
End If
End If

GOVTIN.MoveNext
Wend

'20180626 - we will need to delete from our table, where we have always allow marked with a "Y" in the table_full_name_xref
'Stop
'we wont have any yet. just 1 in testing
'this does where we've previously made a name x-ref
SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match join " & _
      "surehit.dbo.Table_Full_Name_Xref b on " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.[82_NPI] = b.[82_NPI] " & _
      "and (" & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.prv_last_name = b.Outbound_Last_Name " & _
      "and " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.PRV_First_Name = b.outbound_First_Name) " & _
      "or (" & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.prv_last_name = b.inbound_Last_Name " & _
      "and " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.PRV_First_Name = b.inbound_First_Name) " & _
      "where b.always_allow = 'Y' "
x = ExecuteSQL2(SQL, spErr, sqlRow)
'Stop
'20180626 - end removal of always allowed

'20181018 - lets get rid of more dups:
SQL = "delete From " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match " & _
      "WHERE (BLI_Key not IN ( " & _
      "SELECT MIN(BLI_Key) AS bli_key " & _
      "FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match AS Temp_Table_Inbound_No_GOVNPI_Match_1 " & _
      "GROUP BY [82_npi], prv_last_name, prv_first_name  )) "
x = ExecuteSQL2(SQL, spErr, sqlRow)

SQL = "delete From " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match " & _
      "WHERE " & _
      "[82_npi] is null or ltrim(rtrim([82_npi])) = '' or ltrim(rtrim(prv_last_name)) = '' or  ltrim(rtrim(prv_first_name)) = '' "
x = ExecuteSQL2(SQL, spErr, sqlRow)
'Stop
'20181018 - end
'Stop

'********* now we need to check the size of the table we are going to pull from, if > 0 then proceed
'20180703 - we need to say where there is a last name...
DoWeNeedToShowItAgain:
SQL = "SELECT COUNT(*) From " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match where len(ltrim(rtrim(prv_last_name))) > 0 "
'x = ExecuteSQL2(SQL, spErr, sqlRow)
x = ExecuteSQL(SQL, rscol, rsmodal)
flgProcessAgain = "N"
If Trim(rscol(0, 0)) > 0 And strRefreshKeywordAfterFullNameXref <> "N" Then
strRefreshKeywordAfterFullNameXref = ""
'Stop
frmKeywords_no_GOVNPI_Match.Show 1
'20180705
'DoWeNeedToShowItAgain:
'If flgProcessAgain = "Y" Then
    'flgProcessAgain = "N"
'    If strRefreshKeywordAfterFullNameXref = "N" Then 'then we dont care what's left, we said we were done
'        strRefreshKeywordAfterFullNameXref = ""
'    Else

'20180710 - drop and re-create out table
'20180921
If flgProcessAgain = "N" Then
        GoTo DoWeNeedToShowItAgain
End If
GoTo LetsStartItOver
                
        frmKeywords_no_GOVNPI_Match.Show 1
        GoTo DoWeNeedToShowItAgain
'    End If
'End If
'20180705 - end
'Stop
Else
'Stop
End If

'20180628 - We are going to show the form if we are set to
If flgShowAgain = "Y" Then
    flgShowAgain = ""
    SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match join " & _
      "surehit.dbo.Table_Full_Name_Xref b on " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.[82_NPI] = b.[82_NPI] " & _
      "and (" & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.prv_last_name = b.Outbound_Last_Name " & _
      "and " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.PRV_First_Name = b.outbound_First_Name) " & _
      "or (" & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.prv_last_name = b.inbound_Last_Name " & _
      "and " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.PRV_First_Name = b.inbound_First_Name) " & _
      "where b.always_allow = 'Y' "
    x = ExecuteSQL2(SQL, spErr, sqlRow)

DoWeNeedToShowItAgain2:
    '20180703 - we need to include the rec where we have a last name
    'SQL = "SELECT COUNT(*) From " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match "
    SQL = "SELECT COUNT(*) From " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match where ltrim(rtrim(prv_last_name)) > 0 "
    
    'x = ExecuteSQL2(SQL, spErr, sqlRow)
    x = ExecuteSQL(SQL, rscol, rsmodal)
flgProcessAgain = "N"
    If Trim(rscol(0, 0)) > 0 Then
        'Stop
        frmKeywords_no_GOVNPI_Match.Show 1
'DoWeNeedToShowItAgain2:
'If flgProcessAgain = "Y" Then
    flgProcessAgain = "N"
    frmKeywords_no_GOVNPI_Match.Show 1
    GoTo DoWeNeedToShowItAgain2
'End If
'20180705 - end
        
        'Stop
    Else
        'Stop
    End If

End If
'20180628

'Stop
'if count of table > 0 then
'frmKeywords_no_GOVNPI_Match.Show 1
'else
'End If
'20180921 - we need to clear our flag
flgProcessAgain = ""
End Function
Function ShowLastCallForNamesWithSpaces()
'20180618 - this is really the logic that was in Parsing_Routines name related
'this is giving the user one last chance to make any change to first names that have spaces

Dim rscol, rsmodal, x, nRows
Dim rscol1, rsmodal1
Dim z, Y, i, k As Integer
Dim SQL As String
Dim str(), strN()
Dim strF()
Dim BLI_Key()
Dim str1
Dim ipos As Integer
Dim sTokens() As String
Dim strBli_Key()
Dim strFacName, strFacIni As String
Dim lngloop As Long
            
    
        SQL = "Select COUNT(a.[82_First]) from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
              "where a.[82_First] like '% %' "
        k = ExecuteSQL2(SQL, spErr, sqlRow)
        
        If sqlRow > 0 Then

            mainQry = "Drop TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_First_Name] "
            x = ExecuteSQL(mainQry, rscol, rsmodal)
            
            '20180526 - we are going to put more fields
            mainQry = "Drop TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_First_Name2] "
            x = ExecuteSQL(mainQry, rscol, rsmodal)
            mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_First_Name2]( " & _
                "[Office] [nvarchar](50) NULL, " & _
                "[Inbound_Last_Name] [nvarchar](50) NULL, " & _
                "[Inbound_First_Name] [nvarchar](50) NULL, " & _
                "[Inbound_Middle_Init] [nvarchar](50) NULL, " & _
                "[Inbound_Suffix] [nvarchar](50) NULL, " & _
                "[Inbound_Degree] [nvarchar](50) NULL, " & _
                "[NPI] [nvarchar](50) NULL, " & _
                "[Outbound_Last_Name] [nvarchar](50) NULL, " & _
                "[OutBound_First_Name] [nvarchar](50) NULL, " & _
                "[OutBound_Middle_Init] [nvarchar](50) NULL, " & _
                "[Outbound_Suffix] [nvarchar](50) NULL, " & _
                "[Outbound_Degree] [nvarchar](50) NULL, " & _
                "[AddDate] [datetime] NULL CONSTRAINT [DF_Table_First_Name2_AddDate]  DEFAULT (getdate())) "

            x = ExecuteSQL(mainQry, rscol, rsmodal)
 
            mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_First_Name]( " & _
                "[Office] [nvarchar](50) NULL, " & _
                "[Inbound_Last_Name] [nvarchar](50) NULL, " & _
                "[Inbound_First_Name] [nvarchar](50) NULL, " & _
                "[Inbound_Middle_Init] [nvarchar](50) NULL, " & _
                "[OutBound_First_Name] [nvarchar](50) NOT NULL CONSTRAINT [DF_Temp_Table_First_Name_OutBound_First_Name]  DEFAULT (space((0))), " & _
                "[OutBound_Middle_Init] [nvarchar](50) NOT NULL CONSTRAINT [DF_Temp_Table_First_Name_OutBound_Middle_Init]  DEFAULT (space((0))), " & _
                "[AddDate] [datetime] NULL CONSTRAINT [DF_Table_First_Name1_AddDate]  DEFAULT (getdate())) "
            
            x = ExecuteSQL(mainQry, rscol, rsmodal)
            
            '20180527 - maybe we should check to see if its been okay'd from Table_Full_Name_Xref
            strQuery = "Insert into " & STRCLIENT_CODE & ".[dbo].[Temp_Table_First_Name2] " & _
            " (office, inbound_last_name, inbound_first_name, inbound_middle_init, inbound_suffix, inbound_degree, NPI, " & _
            "outbound_last_name, Outbound_First_Name, outbound_middle_init, outbound_suffix, outbound_degree) " & _
            "SELECT DISTINCT a.[85_last_org] as office, a.[82_last_org] as inbound_last_name, a.[82_First] as Inbound_First_Name, a.[82_Middle] as Inbound_Middle_Init, a.[82_Suffix] as Inbound_Suffix, a.[PRV_Degree] as Inbound_Degree, a.[82_NPI] as NPI, " & _
            " ' ' as OutBound_Last_Name, ' ' as OutBound_First_Name, ' ' as OutBound_Middle_Init, ' ' as OutBound_Suffix, ' ' as OutBound_Degree " & _
            "  " & _
            "from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
            "LEFT OUTER JOIN surehit.dbo.Table_Full_Name_Xref " & _
            "ON a.[82_First] = Inbound_first_name and a.[82_last_org] = Inbound_last_name " & _
            "where a.[82_First] like '% %' " & _
            " "
            x = ExecuteSQL2(strQuery, spErr, sqlRow)
        
            strQuery = "Insert into " & STRCLIENT_CODE & ".[dbo].[Temp_Table_First_Name] " & _
            " (Inbound_First_Name, OutBound_First_Name, Inbound_Middle_Init, outbound_Middle_init, office, inbound_last_name ) " & _
            "SELECT DISTINCT a.[82_First] as Inbound_First_Name, ' ' as OutBound_First_Name, " & _
            "a.[82_Middle] as Inbound_Middle_Init, ' ' as OutBound_Middle_Init, [85_last_org] as office, [82_last_org] as inbound_last_name " & _
            "from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
            "LEFT OUTER JOIN surehit.dbo.table_first_name " & _
            "ON a.[82_First] = Inbound_first_name  " & _
            "where a.[82_First] like '% %' " & _
            "AND Inbound_first_name IS NULL "
            x = ExecuteSQL2(strQuery, spErr, sqlRow)
            
            '20140211
            strQuery = "update " & STRCLIENT_CODE & ".[dbo].[Temp_Table_First_Name] set Inbound_First_Name = ltrim(rtrim(Inbound_First_Name)) "
            x = ExecuteSQL2(strQuery, spErr, sqlRow)
            
            '20150623 - added where we do not have a MI already.
            strQuery = "update " & STRCLIENT_CODE & ".[dbo].[Temp_Table_First_Name] " & _
           "set outbound_Middle_init = right(Inbound_First_Name, CHARINDEX(' ', REVERSE(LTRIM(RTRIM(Inbound_First_Name))))), " & _
           "OutBound_First_Name = left(Inbound_First_Name, len(Inbound_First_Name) - CHARINDEX(' ', REVERSE(LTRIM(RTRIM(Inbound_First_Name))), 1)) " & _
           "where ltrim(rtrim(inbound_middle_init)) = '' "
            x = ExecuteSQL2(strQuery, spErr, sqlRow)

            '20150623 - still populate with the same first and middles if the middle already exists.
            strQuery = "update " & STRCLIENT_CODE & ".[dbo].[Temp_Table_First_Name] " & _
            "set outbound_Middle_init = ltrim(rtrim(inbound_middle_init)), " & _
            "OutBound_First_Name = ltrim(rtrim(inBound_First_Name)) " & _
            "where ltrim(rtrim(inbound_middle_init)) <> '' "
            x = ExecuteSQL2(strQuery, spErr, sqlRow)

            strQuery = "update " & STRCLIENT_CODE & ".[dbo].[Temp_Table_First_Name] set outbound_Middle_init = ltrim(rtrim(outbound_Middle_init)), " & _
            "OutBound_First_Name = ltrim(rtrim(OutBound_First_Name)) "
            x = ExecuteSQL2(strQuery, spErr, sqlRow)
            
            'If sqlRow = 0 Then
            'Else
                'Stop
            '20180619 - lets check our count of names with spaces, if none, dont show
            SQL = "Select count(*) FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_First_Name where [inbound_first_name] like '% %' "
            x = ExecuteSQL(SQL, rscol, rsmodal)
            '       cntOutbound = rscol(0, 0)
            If rscol(0, 0) > 0 Then
            '20180710 - commenting this out
                'frmTwoWordFirst.Show 1
            '20180710 - done commenting
            End If
            End If

End Function
Function ShowKeywords()

    mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET [85_last_org]= " & _
        "[82_first] + case len([82_middle]) when 0 then space(0) else space(1) + [82_middle] end + " & _
        "case len([82_last_org]) when 0 then space(0) else space(1) + [82_last_org] end + " & _
        "case len([82_suffix]) when 0 then space(0) else space(1) + [82_suffix] end + " & _
        "case len([prv_degree]) when 0 then space(0) else space(1) + [prv_degree] end " & _
        "WHERE len(ltrim(rtrim([85_last_org])))= 0 "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)


'20140814 - we will set the office name to be first + middle + last + suffix + degree when office = last
    mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET [85_last_org]= " & _
        "[82_first] + case len([82_middle]) when 0 then space(0) else space(1) + [82_middle] end + " & _
        "case len([82_last_org]) when 0 then space(0) else space(1) + [82_last_org] end + " & _
        "case len([82_suffix]) when 0 then space(0) else space(1) + [82_suffix] end + " & _
        "case len([prv_degree]) when 0 then space(0) else space(1) + [prv_degree] end " & _
        "WHERE [85_last_org] = [82_last_org] and len(ltrim(rtrim([82_last_org]))) <> 0 "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20140814 - end

'20180919 - we need to set the 82_NPI when we have a name and the 85_type is 1 and no 82_NPI
    mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET [82_NPI]= [NPI] " & _
        "  " & _
        "  " & _
        "  " & _
        "  " & _
        "WHERE len(ltrim(rtrim([82_last_org]))) > 0 and " & _
        "len(ltrim(rtrim([82_NPI]))) = 0 and " & _
        "[85_type] = '1' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    'Stop
'20180919 - end

ShowKeyword:
        If frmMain.Check1.Value = 1 Then
'  Removing code that does not show names if first and last are all blank
'            mainQry = "Select count([82_Last_Org]) from  dbo.Inbound_EDI_Providers " & _
'                "where ([82_last_org] is not null AND len([82_last_org])>1) OR ([82_first] is not null AND len([82_first])>1)"
'            x = ExecuteSQL(mainQry, rscol, rsmodal)
'            If Trim(rscol(0, 0)) > 0 Then
                Screen.MousePointer = vbDefault

            '20120702 - djs - doing the auto-correct for KNOWN corrections on first load.
            Call keywords


            If Len(spErr) > 0 Then GoTo Keywords_Error
            flgKeywordComplete = "Y"
            'end 20120702 - auto-correct on load
            '20180517 - before we show our keywords, we want to see if we have any full name x-refs
            Call check_for_full_name_xrefs
            '20180517 - end
            '20180813 - lets put this in:
            strShowOfficeOrNames = "OFFICE"
Do_The_Office_Xref:
            Call Office_hit_Office_Xref_table
            
            '20181015
            'strShowOfficeOrNames = "OFFICE"
            '20180812 - table population of offices that do not match
            Call PopulateTablePriorToKeywords_Office
            ''20181015 - if we dont have any recs then dont show the table:
            mainQry = "Select count(bli_key) from  " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match "
            x = ExecuteSQL(mainQry, rscol, rsmodal)
            If Trim(rscol(0, 0)) > 0 Then
                'frmKeywords.Show 1
                'Call ShowKeywords_NoMatchGOVTIN
                frmKeywords_no_GOVNPI_Match.Show 1
                If strWeAreLazy = "OFFICE" Then
                Else
                GoTo Do_The_Office_Xref
                End If
                'Stop
                'frmOffice_Xref.Show 1 'this is what we want to show on doublclick
                DoEvents
            End If
            strShowOfficeOrNames = ""
            '20181015 - end
            '20180812 - table popuation prior to possibly loading frmKeywords
            Call PopulateTablePriorToKeywords
            '20180812 - end
            
            '20181019 - we want to delete where we dont have names if we are doing the names...
                        '20181019 - we want to delete where we dont have names if we are doing the names...
            SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match  " & _
            " " & _
            "where [prv_last_name] = '' or " & _
            " [prv_last_name] is null "
            x = ExecuteSQL2(SQL, spErr, sqlRow)
        
            ''20180812 - if we dont have any recs then dont show the table:
            mainQry = "Select count(bli_key) from  " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match "
            x = ExecuteSQL(mainQry, rscol, rsmodal)
            If Trim(rscol(0, 0)) > 0 Then
                
                'Stop 'we dont need to show Keywords anymore
                'frmKeywords.Show 1
                'strShowOfficeOrNames should be ""
                frmKeywords_no_GOVNPI_Match.Show 1
                DoEvents
            End If
            '20180812 - end
                'x = ShortDelay()
                Screen.MousePointer = vbHourglass
'            Else
'                MsgBox ("82_Last_Org and 82_First fields are all blank")
'            End If
        End If
        If flgKeywordComplete = "N" Then
            Call keywords
            If Len(spErr) > 0 Then GoTo Keywords_Error
            flgKeywordComplete = "Y"
        Else
            If flgDoKeyword = "Y" Then
                Call keywords
                If Len(spErr) > 0 Then GoTo Keywords_Error
                flgKeywordComplete = "Y"
                flgDoKeyword = "N"
            End If
        End If
        If flgShowAgain = "Y" Then
        'we should move our 85_names to 82_names if the 82_names are blank
            flgShowAgain = "N"
            GoTo ShowKeyword
        End If

'Procedure ends on 7/28/04 by Raju
Show_Keywords_Exit:
    Exit Function

Keywords_Error:
'20121206
    '20120207 - this is where it errors
    '?err.Description
    '[Microsoft][ODBC SQL Server Driver][SQL Server]Violation of PRIMARY KEY constraint 'PK_EDI_Providers_1'.
    'Cannot insert duplicate key in object 'dbo.EDI_Providers'.
    If Len(spErr) > 0 Then
        If InStr(1, UCase(spErr), "DUPLICATE") = 0 Then
                x = Error_Message("Keywords Failed")
                x = MsgBox(spErr & vbCrLf & vbCrLf & "Whatcha wanna do?  Choose OK to continue to next file and CANCEL to end the program.", vbOKCancel, "Houston, we have a problem... ERROR")
                mainQry = "if exists (select * from tempdb..sysobjects where name = '##ReProcess') drop table ##ReProcess"
                x = ExecuteSQL2(mainQry, spErr, sqlRow)
        Else
            spErr = ""
        End If

    End If

'    x = Error_Message("Keywords Failed")
'    x = MsgBox(spErr & vbCrLf & vbCrLf & "Whatcha wanna do?  Choose OK to continue to next file and CANCEL to end the program.", vbOKCancel, "Big Ass ERROR")
'    mainQry = "if exists (select * from tempdb..sysobjects where name = '##ReProcess') drop table ##ReProcess"
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'    spErr = ""
    'GoTo Show_Keywords_Exit
'20121206 - end


End Function
Function ShowKeywords_New()

    mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET [85_last_org]= " & _
        "[82_first] + case len([82_middle]) when 0 then space(0) else space(1) + [82_middle] end + " & _
        "case len([82_last_org]) when 0 then space(0) else space(1) + [82_last_org] end + " & _
        "case len([82_suffix]) when 0 then space(0) else space(1) + [82_suffix] end + " & _
        "case len([prv_degree]) when 0 then space(0) else space(1) + [prv_degree] end " & _
        "WHERE len(ltrim(rtrim([85_last_org])))= 0 "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)


'20140814 - we will set the office name to be first + middle + last + suffix + degree when office = last
'    mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET [85_last_org]= " & _
        "[82_first] + case len([82_middle]) when 0 then space(0) else space(1) + [82_middle] end + " & _
        "case len([82_last_org]) when 0 then space(0) else space(1) + [82_last_org] end + " & _
        "case len([82_suffix]) when 0 then space(0) else space(1) + [82_suffix] end + " & _
        "case len([prv_degree]) when 0 then space(0) else space(1) + [prv_degree] end " & _
        "WHERE [85_last_org] = [82_last_org] and len(ltrim(rtrim([82_last_org]))) <> 0 "
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20140814 - end
'20140814 - we will set the office name to be first + middle + last + suffix + degree when office = last
'20190131 - adding 82_last_org <> 82_first
    mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET [85_last_org]= " & _
        "left([82_first] + case len([82_middle]) when 0 then space(0) else space(1) + [82_middle] end + " & _
        "case len([82_last_org]) when 0 then space(0) else space(1) + [82_last_org] end + " & _
        "case len([82_suffix]) when 0 then space(0) else space(1) + [82_suffix] end + " & _
        "case len([prv_degree]) when 0 then space(0) else space(1) + [prv_degree] end , 50) " & _
        "WHERE [85_last_org] = [82_last_org] and [82_last_org] <> [82_first] and len(ltrim(rtrim([82_last_org]))) <> 0 "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20140814 - end

'20180919 - we need to set the 82_NPI when we have a name and the 85_type is 1 and no 82_NPI
'20181203 - not too sure that we should do this for VBA tho, maybe additionally we set the 82_type to 3 or 9
'so then we know that we should delete the 82_NPI.
    mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET [82_NPI]= [NPI] " & _
        "  " & _
        "  " & _
        "  " & _
        "  " & _
        "WHERE len(ltrim(rtrim([82_last_org]))) > 0 and " & _
        "len(ltrim(rtrim([82_NPI]))) = 0 and " & _
        "[85_type] = '1' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    'Stop
'20180919 - end

ShowKeyword:
        If frmMain.Check1.Value = 1 Then
'  Removing code that does not show names if first and last are all blank
'            mainQry = "Select count([82_Last_Org]) from  dbo.Inbound_EDI_Providers " & _
'                "where ([82_last_org] is not null AND len([82_last_org])>1) OR ([82_first] is not null AND len([82_first])>1)"
'            x = ExecuteSQL(mainQry, rscol, rsmodal)
'            If Trim(rscol(0, 0)) > 0 Then
                Screen.MousePointer = vbDefault

            '20120702 - djs - doing the auto-correct for KNOWN corrections on first load.
            Call keywords


            If Len(spErr) > 0 Then GoTo Keywords_Error
            flgKeywordComplete = "Y"
            'end 20120702 - auto-correct on load
            '20180517 - before we show our keywords, we want to see if we have any full name x-refs
            Call check_for_full_name_xrefs
            '20180517 - end
            '20180813 - lets put this in:
            strShowOfficeOrNames = "OFFICE"
Do_The_Office_Xref:
            Call Office_hit_Office_Xref_table
            
            '20181015
            'strShowOfficeOrNames = "OFFICE"
            '20180812 - table population of offices that do not match
            Call PopulateTablePriorToKeywords_Office
            ''20181015 - if we dont have any recs then dont show the table:
            mainQry = "Select count(bli_key) from  " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match "
            x = ExecuteSQL(mainQry, rscol, rsmodal)
            If Trim(rscol(0, 0)) > 0 Then
                'frmKeywords.Show 1
                'Call ShowKeywords_NoMatchGOVTIN
                '20181218 - we keep showing the same 2 offices here
                frmKeywords_no_GOVNPI_Match.Show 1
                If strWeAreLazy = "OFFICE" Then
                '20181119 - lets clear it.
                    strWeAreLazy = ""
                '20181119 - end
                Else
                GoTo Do_The_Office_Xref
                End If
                'Stop
                'frmOffice_Xref.Show 1 'this is what we want to show on doublclick
                DoEvents
            End If
            strShowOfficeOrNames = ""
            '20181015 - end
            '20180812 - table popuation prior to possibly loading frmKeywords
            Call PopulateTablePriorToKeywords
            '20180812 - end
            
            '20181019 - we want to delete where we dont have names if we are doing the names...
                        '20181019 - we want to delete where we dont have names if we are doing the names...
            SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match  " & _
            " " & _
            "where [prv_last_name] = '' or " & _
            " [prv_last_name] is null "
            x = ExecuteSQL2(SQL, spErr, sqlRow)
        
            ''20180812 - if we dont have any recs then dont show the table:
            mainQry = "Select count(bli_key) from  " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match "
            x = ExecuteSQL(mainQry, rscol, rsmodal)
            If Trim(rscol(0, 0)) > 0 Then
                
                'Stop 'we dont need to show Keywords anymore
                'frmKeywords.Show 1
                frmKeywords_no_GOVNPI_Match.Show 1
                DoEvents
            End If
            '20180812 - end
                'x = ShortDelay()
                Screen.MousePointer = vbHourglass
'            Else
'                MsgBox ("82_Last_Org and 82_First fields are all blank")
'            End If
        End If
        If flgKeywordComplete = "N" Then
            Call keywords
            If Len(spErr) > 0 Then GoTo Keywords_Error
            flgKeywordComplete = "Y"
        Else
            If flgDoKeyword = "Y" Then
                Call keywords
                If Len(spErr) > 0 Then GoTo Keywords_Error
                flgKeywordComplete = "Y"
                flgDoKeyword = "N"
            End If
        End If
        If flgShowAgain = "Y" Then
        'we should move our 85_names to 82_names if the 82_names are blank
            flgShowAgain = "N"
            GoTo ShowKeyword
        End If

'Procedure ends on 7/28/04 by Raju
Show_Keywords_Exit:
    Exit Function

Keywords_Error:
'20121206
    '20120207 - this is where it errors
    '?err.Description
    '[Microsoft][ODBC SQL Server Driver][SQL Server]Violation of PRIMARY KEY constraint 'PK_EDI_Providers_1'.
    'Cannot insert duplicate key in object 'dbo.EDI_Providers'.
    If Len(spErr) > 0 Then
        If InStr(1, UCase(spErr), "DUPLICATE") = 0 Then
                x = Error_Message("Keywords Failed")
                x = MsgBox(spErr & vbCrLf & vbCrLf & "Whatcha wanna do?  Choose OK to continue to next file and CANCEL to end the program.", vbOKCancel, "Houston, we have a problem... ERROR")
                mainQry = "if exists (select * from tempdb..sysobjects where name = '##ReProcess') drop table ##ReProcess"
                x = ExecuteSQL2(mainQry, spErr, sqlRow)
        Else
            spErr = ""
        End If

    End If

'    x = Error_Message("Keywords Failed")
'    x = MsgBox(spErr & vbCrLf & vbCrLf & "Whatcha wanna do?  Choose OK to continue to next file and CANCEL to end the program.", vbOKCancel, "Big Ass ERROR")
'    mainQry = "if exists (select * from tempdb..sysobjects where name = '##ReProcess') drop table ##ReProcess"
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'    spErr = ""
    'GoTo Show_Keywords_Exit
'20121206 - end


End Function
Function ShowKeywords_No_GOV_Office()
           
           Call PopulateTablePriorToKeywords_Office_No_GOV
            ''20181015 - if we dont have any recs then dont show the table:
            mainQry = "Select count(bli_key) from  " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match "
            x = ExecuteSQL(mainQry, rscol, rsmodal)
            If Trim(rscol(0, 0)) > 0 Then
                'frmKeywords.Show 1
                'Call ShowKeywords_NoMatchGOVTIN
                strShowOfficeOrNames = "OFFICENOGOV"
                frmKeywords_no_GOVNPI_Match.Show 1
                If strWeAreLazy = "OFFICE" Or strWeAreLazy = "OFFICENOGOV" Then
                Else
                '20181031 - i dont think we want to do any more x-ref becuase we just said what the office will be.
                'Stop
                'do we fall in here?
                'GoTo Do_The_Office_Xref
                End If
                'Stop
                'frmOffice_Xref.Show 1 'this is what we want to show on doublclick
                DoEvents
            End If
            strShowOfficeOrNames = ""
            '20181015 - end
            
            '20181119 - we are done if strWeAreLazy = "OFFICENOGOV"
            If strWeAreLazy = "OFFICENOGOV" Then
                strWeAreLazy = ""
                GoTo Show_Keywords_Exit
            End If
            '20181119 - end
            
            '20180812 - table popuation prior to possibly loading frmKeywords
            Call PopulateTablePriorToKeywords
            '20180812 - end
            
            '20181019 - we want to delete where we dont have names if we are doing the names...
                        '20181019 - we want to delete where we dont have names if we are doing the names...
            SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match  " & _
            " " & _
            "where [prv_last_name] = '' or " & _
            " [prv_last_name] is null "
            x = ExecuteSQL2(SQL, spErr, sqlRow)
        
            ''20180812 - if we dont have any recs then dont show the table:
            mainQry = "Select count(bli_key) from  " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match "
            x = ExecuteSQL(mainQry, rscol, rsmodal)
            If Trim(rscol(0, 0)) > 0 Then
                
                'Stop 'we dont need to show Keywords anymore
                'frmKeywords.Show 1
                frmKeywords_no_GOVNPI_Match.Show 1
                DoEvents
            End If
            '20180812 - end
                'x = ShortDelay()
                Screen.MousePointer = vbHourglass
'            Else
'                MsgBox ("82_Last_Org and 82_First fields are all blank")
'            End If
        'End If
        If flgKeywordComplete = "N" Then
            Call keywords
            If Len(spErr) > 0 Then GoTo Keywords_Error
            flgKeywordComplete = "Y"
        Else
            If flgDoKeyword = "Y" Then
                Call keywords
                If Len(spErr) > 0 Then GoTo Keywords_Error
                flgKeywordComplete = "Y"
                flgDoKeyword = "N"
            End If
        End If
        If flgShowAgain = "Y" Then
        'we should move our 85_names to 82_names if the 82_names are blank
            flgShowAgain = "N"
            'Stop
            'stopstopstop
            'we fell in here when we hit close on the individual name x-ref window
            'looks like we can just close the form we are on.
            'do we fall in here?
            'GoTo ShowKeyword
        End If

'Procedure ends on 7/28/04 by Raju
Show_Keywords_Exit:
    Exit Function

Keywords_Error:
'20121206
    '20120207 - this is where it errors
    '?err.Description
    '[Microsoft][ODBC SQL Server Driver][SQL Server]Violation of PRIMARY KEY constraint 'PK_EDI_Providers_1'.
    'Cannot insert duplicate key in object 'dbo.EDI_Providers'.
    If Len(spErr) > 0 Then
        If InStr(1, UCase(spErr), "DUPLICATE") = 0 Then
                x = Error_Message("Keywords Failed")
                x = MsgBox(spErr & vbCrLf & vbCrLf & "Whatcha wanna do?  Choose OK to continue to next file and CANCEL to end the program.", vbOKCancel, "Houston, we have a problem... ERROR")
                mainQry = "if exists (select * from tempdb..sysobjects where name = '##ReProcess') drop table ##ReProcess"
                x = ExecuteSQL2(mainQry, spErr, sqlRow)
        Else
            spErr = ""
        End If

    End If

'    x = Error_Message("Keywords Failed")
'    x = MsgBox(spErr & vbCrLf & vbCrLf & "Whatcha wanna do?  Choose OK to continue to next file and CANCEL to end the program.", vbOKCancel, "Big Ass ERROR")
'    mainQry = "if exists (select * from tempdb..sysobjects where name = '##ReProcess') drop table ##ReProcess"
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'    spErr = ""
    'GoTo Show_Keywords_Exit
'20121206 - end


End Function

Function PopulateTablePriorToKeywords_new()
Dim x, nRows
Dim SQL As String
    'SQL = "SELECT [85_Last_Org],[82_Last_Org],[82_First],[82_Middle],[82_Suffix],PRV_Degree, ZP4_Addr1, Zp4_Addr2, Zp4_City, Zp4_State, Zp4_Zip, Zp4_Zip4, ZP4_Addr1_FA, ZP4_leftovers_FA, Zp4_City_FA, Zp4_State_FA, Zp4_Zip_FA, Zp4_Zip4_FA FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & strSort
    '20180605 - we only want to show the recs that the 1st and last didnt match to gov NPI
    'maybe a recordset?
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
Dim temp_results_GOV_Values As New ADODB.Recordset
Dim GOV_Values_Office As New ADODB.Recordset

'20190624
Dim temp_results_GOV_Values_Office As New ADODB.Recordset

If npConn.State = adStateOpen Then npConn.Close
Call GOVNPI_Conn

'20180605 - create a temp table for holding the key we want to show
'first
            mainQry = "Drop TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Inbound_No_GOVNPI_Match] "
            x = ExecuteSQL(mainQry, rscol, rsmodal)
            'mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Inbound_No_GOVNPI_Match]( " & _
            '    "[BLI_Key] [bigint] NOT NULL, " & _
            '    "[82_NPI] [varchar](20) NULL) "
            '    '[BLI_Key] [bigint] IDENTITY(1,1) NOT NULL,
'            PRV_Last_name   varchar(35) Checked
'PRV_First_Name  varchar(20) Checked
'PRV_Middle_Name varchar(20) Checked
'PRV_Prefix  varchar(5)  Checked
'PRV_Suffix  varchar(5)  Checked
'PRV_Credential  varchar(20) Checked

'20181113 - this comes up after the showing of offices that did not match the office in the govnpi table
'this was just before us showing the names that did not match
'then this came up after we hit the lazy button on the office recs that did not have an office in govnpi
'20181119 - this one comes up second.
            mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Inbound_No_GOVNPI_Match]( " & _
                "[BLI_Key] [bigint] NOT NULL, " & _
                "[82_NPI] [varchar](20) NULL, " & _
                "[85_Last_Org] [varchar] (50) NULL, " & _
                "PRV_Last_Name [varchar] (50) NULL, " & _
                "PRV_First_Name [varchar] (50) NULL, " & _
                "PRV_Middle_Name [varchar] (50) NULL, " & _
                "PRV_SUffix [varchar] (50) NULL, " & _
                "PRV_Degree [varchar] (10) NULL, " & _
                "GOV_PRV_Last_name   [varchar] (35) NULL, " & _
                "GOV_PRV_First_Name  [varchar] (20) NULL, " & _
                "GOV_PRV_Middle_Name [varchar] (20) NULL, " & _
                "GOV_PRV_Prefix  [varchar] (5) NULL, " & _
                "GOV_PRV_Suffix  [varchar] (5) NULL, " & _
                "GOV_PRV_Credential  [varchar] (20) NULL, " & _
                "Always_Allow [varchar] (1) NOT NULL)   "
                
                'Always_Allow [varchar] (1) NULL
                '"[BLI_Key] [bigint] NOT NULL, " & _
                '"[82_NPI] [varchar](20) NULL) "
            
            x = ExecuteSQL(mainQry, rscol, rsmodal)
            mainQry = "Drop TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Inbound_GOVNPI_Match] "
            x = ExecuteSQL(mainQry, rscol, rsmodal)
            mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Inbound_GOVNPI_Match]( " & _
                "[BLI_Key] [bigint] NOT NULL, " & _
                "[82_NPI] [varchar](20) NULL, " & _
                "[85_Last_Org] [varchar] (50) NULL, " & _
                "PRV_Last_Name [varchar] (50) NULL, " & _
                "PRV_First_Name [varchar] (50) NULL, " & _
                "PRV_Middle_Name [varchar] (50) NULL, " & _
                "PRV_SUffix [varchar] (50) NULL, " & _
                "PRV_Degree [varchar] (10) NULL, " & _
                "GOV_PRV_Last_name   [varchar] (35) NULL, " & _
                "GOV_PRV_First_Name  [varchar] (20) NULL, " & _
                "GOV_PRV_Middle_Name [varchar] (20) NULL, " & _
                "GOV_PRV_Prefix  [varchar] (5) NULL, " & _
                "GOV_PRV_Suffix  [varchar] (5) NULL, " & _
                "GOV_PRV_Credential  [varchar] (20) NULL) "
                '[BLI_Key] [bigint] IDENTITY(1,1) NOT NULL,
            x = ExecuteSQL(mainQry, rscol, rsmodal)
'20180605 - end
If GOVTIN.State = adStateOpen Then GOVTIN.Close
'from gov we will use:
'PRV_Last_name, PRV_First_Name, PRV_Middle_Name, PRV_Suffix, PRV_Credential
'20180809 - adding NPI to this for the office records
'mainQry = "select isnull([82_Last_Org],space(0)),isnull([82_First],space(0)),isnull([82_NPI],space(0)),isnull(bli_key,space(0)),isnull([82_middle],space(0)),isnull([82_suffix],space(0)),isnull(prv_degree,space(0)),isnull([85_last_org],space(0)),isnull([NPI],space(0)) from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers "
mainQry = "select isnull([82_Last_Org],space(0)),isnull([82_First],space(0)),isnull([82_NPI],space(0)),isnull(bli_key,space(0)),isnull([82_middle],space(0)),isnull([82_suffix],space(0)),isnull(prv_degree,space(0)),isnull([85_last_org],space(0)),isnull([NPI],space(0)) " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
          "where len(isnull([82_Last_Org],space(0))) > 0 "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close

'left(replace(Gov_NPI.dbo.Government_NPI.prv_credential,'.', ''),10)
'mainQry = "select Gov_NPI.dbo.Government_NPI.NPI, Gov_NPI.dbo.Government_NPI.prv_last_name, Gov_NPI.dbo.Government_NPI.prv_first_name, Gov_NPI.dbo.Government_NPI.prv_middle_name, Gov_NPI.dbo.Government_NPI.prv_suffix, Gov_NPI.dbo.Government_NPI.prv_credential " & _

'20190624 - comment - here we select from got where the GOV NPI has same name and NPI
mainQry = "select Gov_NPI.dbo.Government_NPI.NPI, Gov_NPI.dbo.Government_NPI.prv_last_name, Gov_NPI.dbo.Government_NPI.prv_first_name, Gov_NPI.dbo.Government_NPI.prv_middle_name, Gov_NPI.dbo.Government_NPI.prv_suffix, left(replace(Gov_NPI.dbo.Government_NPI.prv_credential,'.', ''),10) " & _
          "from gov_npi.dbo.government_npi " & _
          "where " & _
          "Gov_NPI.dbo.Government_NPI.prv_first_name = '" & GOVTIN(1) & "' and " & _
          "Gov_NPI.dbo.Government_NPI.[prv_last_name] = '" & GOVTIN(0) & "' and " & _
          "gov_npi.dbo.government_npi.npi = '" & GOVTIN(2) & "' "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic

'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

    '20190624 - comment if we found a match , we insert into the Match table
    SQL = "Insert into " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_GOVNPI_Match (BLI_Key, [82_NPI]) " & _
          "select '" & GOVTIN(3) & "', '" & GOVTIN(2) & "'   "
'      "select '" & GOVTIN(3) & "', '" & GOVTIN(2) & "' where ltrim(rtrim('" & GOVTIN(2) & "')) <> ''  "
      
    x = ExecuteSQL2(SQL, spErr, sqlRow)
      
Else
    
'20190624 - if we did not find a match, we want to insert it in the table with our 82 NPI value
    If IsNull(GOV_Values) Then
    
        If temp_results_GOV_Values.State = adStateOpen Then temp_results_GOV_Values.Close
            mainQry = "select Gov_NPI.dbo.Government_NPI.NPI, Gov_NPI.dbo.Government_NPI.prv_last_name, Gov_NPI.dbo.Government_NPI.prv_first_name, Gov_NPI.dbo.Government_NPI.prv_middle_name, Gov_NPI.dbo.Government_NPI.prv_suffix, left(replace(Gov_NPI.dbo.Government_NPI.prv_credential,'.', ''),10) " & _
                "from gov_npi.dbo.government_npi " & _
                "where " & _
                "gov_npi.dbo.government_npi.npi = '" & GOVTIN(2) & "' "
        temp_results_GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
    'If GOV_Values(1) Is Null Or GOV_Values(1) = "" Then
            If IsNull(temp_results_GOV_Values) Then
                SQL = "Insert into " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match ([85_last_Org],[BLI_Key],[82_NPI], PRV_Last_Name, PRV_First_Name, PRV_Middle_Name , PRV_SUffix ,PRV_Degree ,  GOV_PRV_Last_name, GOV_PRV_First_Name  , GOV_PRV_Middle_Name ,  GOV_PRV_Prefix ,  GOV_PRV_Suffix,  GOV_PRV_Credential, Always_Allow) " & _
                    "select '" & Replace(GOVTIN(7), "'", "") & "' , '" & GOVTIN(3) & "', '" & GOVTIN(2) & "' , '" & Replace(GOVTIN(0), "'", "") & "', '" & Replace(GOVTIN(1), "'", "") & "', '" & Replace(GOVTIN(4), "'", "") & "', '" & GOVTIN(5) & "', '" & GOVTIN(6) & "' , '', '', '', '',  '', '', ''       "
                x = ExecuteSQL2(SQL, spErr, sqlRow)
    
            Else
                SQL = "Insert into " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match ([85_last_Org],[BLI_Key],[82_NPI], PRV_Last_Name, PRV_First_Name, PRV_Middle_Name , PRV_SUffix ,PRV_Degree ,  GOV_PRV_Last_name, GOV_PRV_First_Name  , GOV_PRV_Middle_Name ,  GOV_PRV_Prefix ,  GOV_PRV_Suffix,  GOV_PRV_Credential, Always_Allow) " & _
                    "select '" & Replace(GOVTIN(7), "'", "") & "' , '" & GOVTIN(3) & "', '" & GOVTIN(2) & "' , '" & Replace(GOVTIN(0), "'", "") & "', '" & Replace(GOVTIN(1), "'", "") & "', '" & Replace(GOVTIN(4), "'", "") & "', '" & GOVTIN(5) & "', '" & GOVTIN(6) & "' , '" & Replace(temp_results_GOV_Values(1), "'", "") & "', '" & Replace(temp_results_GOV_Values(2), "'", "") & "', '" & Replace(temp_results_GOV_Values(3), "'", "") & "', '',  '" & temp_results_GOV_Values(4) & "', '" & temp_results_GOV_Values(5) & "', ''       "
    '      "select '" & GOVTIN(7) & "' , '" & GOVTIN(3) & "', '" & GOVTIN(2) & "' , '" & GOVTIN(0) & "', '" & GOVTIN(1) & "', '" & GOVTIN(4) & "', '" & GOVTIN(5) & "', '" & GOVTIN(6) & "' , '" & temp_results_GOV_Values(1) & "', '" & temp_results_GOV_Values(2) & "', '" & temp_results_GOV_Values(3) & "', '',  '" & temp_results_GOV_Values(4) & "', '" & temp_results_GOV_Values(5) & "', ''       "

    '      "select '" & GOVTIN(7) & "' , '" & GOVTIN(3) & "', '" & GOVTIN(2) & "' , '" & GOVTIN(0) & "', '" & GOVTIN(1) & "', '" & GOVTIN(4) & "', , '" & GOVTIN(5) & "', , '" & GOVTIN(6) & "' , '', '', '', '', , '', ''       "
    '      "select '" & GOVTIN(3) & "', '" & GOVTIN(2) & "' where ltrim(rtrim('" & GOVTIN(2) & "')) <> ''  "
                x = ExecuteSQL2(SQL, spErr, sqlRow)
            End If
        'End If
    Else
            If temp_results_GOV_Values.State = adStateOpen Then temp_results_GOV_Values.Close
            mainQry = "select Gov_NPI.dbo.Government_NPI.NPI, Gov_NPI.dbo.Government_NPI.prv_last_name, Gov_NPI.dbo.Government_NPI.prv_first_name, Gov_NPI.dbo.Government_NPI.prv_middle_name, Gov_NPI.dbo.Government_NPI.prv_suffix, left(replace(Gov_NPI.dbo.Government_NPI.prv_credential,'.', ''),10) " & _
                "from gov_npi.dbo.government_npi " & _
                "where " & _
                "gov_npi.dbo.government_npi.npi = '" & GOVTIN(2) & "' "
        temp_results_GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
        
                SQL = "Insert into " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match ([85_last_Org],[BLI_Key],[82_NPI], PRV_Last_Name, PRV_First_Name, PRV_Middle_Name , PRV_SUffix ,PRV_Degree ,  GOV_PRV_Last_name, GOV_PRV_First_Name  , GOV_PRV_Middle_Name ,  GOV_PRV_Prefix ,  GOV_PRV_Suffix,  GOV_PRV_Credential, Always_Allow) " & _
                    "select '" & Replace(GOVTIN(7), "'", "") & "' , '" & GOVTIN(3) & "', '" & GOVTIN(2) & "' , '" & Replace(GOVTIN(0), "'", "") & "', '" & Replace(GOVTIN(1), "'", "") & "', '" & Replace(GOVTIN(4), "'", "") & "', '" & GOVTIN(5) & "', '" & GOVTIN(6) & "' , '" & Replace(temp_results_GOV_Values(1), "'", "") & "', '" & Replace(temp_results_GOV_Values(2), "'", "") & "', '" & Replace(temp_results_GOV_Values(3), "'", "") & "', '',  '" & temp_results_GOV_Values(4) & "', '" & temp_results_GOV_Values(5) & "', ''       "
                x = ExecuteSQL2(SQL, spErr, sqlRow)
    
    End If
    
'    Else
'    SQL = "Insert into " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match ([85_last_Org],[BLI_Key],[82_NPI], PRV_Last_Name, PRV_First_Name, PRV_Middle_Name , PRV_SUffix ,PRV_Degree ,  GOV_PRV_Last_name, GOV_PRV_First_Name  , GOV_PRV_Middle_Name ,  GOV_PRV_Prefix ,  GOV_PRV_Suffix,  GOV_PRV_Credential, Always_Allow) " & _
      "select '" & Replace(GOVTIN(7), "'", "") & "' , '" & GOVTIN(3) & "', '" & GOVTIN(2) & "' , '" & Replace(GOVTIN(0), "'", "") & "', '" & Replace(GOVTIN(1), "'", "") & "', '" & Replace(GOVTIN(4), "'", "") & "', '" & GOVTIN(5) & "', '" & GOVTIN(6) & "' , '" & Replace(temp_results_GOV_Values(1), "'", "") & "', '" & Replace(temp_results_GOV_Values(2), "'", "") & "', '" & Replace(temp_results_GOV_Values(3), "'", "") & "', '',  '" & temp_results_GOV_Values(4) & "', '" & temp_results_GOV_Values(5) & "', ''       "
    '      "select '" & GOVTIN(7) & "' , '" & GOVTIN(3) & "', '" & GOVTIN(2) & "' , '" & GOVTIN(0) & "', '" & GOVTIN(1) & "', '" & GOVTIN(4) & "', '" & GOVTIN(5) & "', '" & GOVTIN(6) & "' , '" & temp_results_GOV_Values(1) & "', '" & temp_results_GOV_Values(2) & "', '" & temp_results_GOV_Values(3) & "', '',  '" & temp_results_GOV_Values(4) & "', '" & temp_results_GOV_Values(5) & "', ''       "

    '      "select '" & GOVTIN(7) & "' , '" & GOVTIN(3) & "', '" & GOVTIN(2) & "' , '" & GOVTIN(0) & "', '" & GOVTIN(1) & "', '" & GOVTIN(4) & "', , '" & GOVTIN(5) & "', , '" & GOVTIN(6) & "' , '', '', '', '', , '', ''       "
    '      "select '" & GOVTIN(3) & "', '" & GOVTIN(2) & "' where ltrim(rtrim('" & GOVTIN(2) & "')) <> ''  "
'      x = ExecuteSQL2(SQL, spErr, sqlRow)

End If
'End If

'GOVTIN.MoveNext
'Wend


'20180809 - Gerard asked we do offices to GOVNPI also
'we need to move the govtin.movenext and the wend to below this
'Gov_NPI.dbo.Government_NPI.prv_offname = '" & GOVTIN(7) & "' and
If GOV_Values_Office.State = adStateOpen Then GOV_Values_Office.Close

'20180928 - added the 4 apostrophes to get rid of single apostrophe when reading in
'20181018 - was just the 4 apostrophes in offname
'mainQry = "select Gov_NPI.dbo.Government_NPI.NPI, ltrim(rtrim(replace(replace(replace(replace(replace(replace(replace(replace(replace(Gov_NPI.dbo.Government_NPI.prv_offname,'''',''),'.',''),' LLC',''),' INC',''),' LLP',''),' PLLC',''),' PC',''),' LTD','') ,',',''))) " & _
          "from gov_npi.dbo.government_npi " & _
          "where " & _
          " " & _
          "ltrim(rtrim(Gov_NPI.dbo.Government_NPI.[prv_last_name])) = '' and " & _
          "gov_npi.dbo.government_npi.npi = '" & GOVTIN(8) & "' "
'GOV_Values_Office.Open mainQry, npConn, adOpenStatic, adLockOptimistic
 
'If Not GOV_Values_Office.EOF Then
''GOV_Values_Office(1) = Replace(GOV_Values_Office(1), "'", "")
'SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match  " & _
      " " & _
      "where [82_NPI] = '" & GOVTIN(8) & "' and " & _
      " [85_last_org] = '" & GOV_Values_Office(1) & "' "
'x = ExecuteSQL2(SQL, spErr, sqlRow)
'End If
'20180809 - end


GOVTIN.MoveNext
Wend

'20180626 - we will need to delete from our table, where we have always allow marked with a "Y" in the table_full_name_xref
'Stop
'we wont have any yet. just 1 in testing
'this does where we've previously made a name x-ref
      
SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match " & _
      "from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match join " & _
      "surehit.dbo.Table_Full_Name_Xref b on " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.[82_NPI] = b.[82_NPI] " & _
      "and ((" & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.prv_last_name = b.Outbound_Last_Name " & _
      "and " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.PRV_First_Name = b.outbound_First_Name) " & _
      "or (" & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.prv_last_name = b.inbound_Last_Name " & _
      "and " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.PRV_First_Name = b.inbound_First_Name)) " & _
      "where b.always_allow = 'Y' "
x = ExecuteSQL2(SQL, spErr, sqlRow)
'Stop
'20180626 - end removal of always allowed

'20180919 - lets delete where the name and NPI match

'20180919 - end

'20180712 - lets delete our dups
SQL = "delete From " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match " & _
      "WHERE (BLI_Key not IN ( " & _
      "SELECT MIN(BLI_Key) AS bli_key " & _
      "FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match AS Temp_Table_Inbound_No_GOVNPI_Match_1 " & _
      "GROUP BY [85_Last_Org], PRV_Last_Name, PRV_First_Name, PRV_Middle_Name, PRV_SUffix, PRV_Degree)) "
x = ExecuteSQL2(SQL, spErr, sqlRow)
'20180712 - done deleting dups

'20180812 - lets delete our Offices with a "Y"
'20181018 - we are not showing offices here, so we dont need this.
'SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match join " & _
      "surehit.dbo.Office_Xref b on " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.[82_NPI] = b.[NPI] " & _
      "and " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.[85_last_org] = b.Office_In " & _
      "where b.always_allow = 'Y' "
'x = ExecuteSQL2(SQL, spErr, sqlRow)
'Stop

'20181018 - lets delete our recs where our office equals the adjusted offices
'nevermind, we dont need this here, since our table does not have the gov_prvoffice field
'SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match " & _
      "WHERE (" & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.[85_Last_Org] = " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.GOV_PRVOFFICE) "
'x = ExecuteSQL2(SQL, spErr, sqlRow)
'20181018 - end

If flgShowAgain = "N" Or flgProcessAgain = "N" Then
'Exit Sub
End If
'20180812 - done deleting our Offices with a "Y"

''20180810 - if we dont have any recs then dont show the table:
'    mainQry = "Select count(bli_key) from  " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match "
'    x = ExecuteSQL(mainQry, rscol, rsmodal)
'    If Trim(rscol(0, 0)) = 0 Then
'    Exit Sub
'    'Call cmdCloseView_Click
'        Unload frmKeywords
'        viewTable = ""
'        GoTo WeHaveNothingToShow
'    End If
''20180810 - end

End Function
Function PopulateTablePriorToKeywords()
Dim x, nRows
Dim SQL As String
    'SQL = "SELECT [85_Last_Org],[82_Last_Org],[82_First],[82_Middle],[82_Suffix],PRV_Degree, ZP4_Addr1, Zp4_Addr2, Zp4_City, Zp4_State, Zp4_Zip, Zp4_Zip4, ZP4_Addr1_FA, ZP4_leftovers_FA, Zp4_City_FA, Zp4_State_FA, Zp4_Zip_FA, Zp4_Zip4_FA FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & strSort
    '20180605 - we only want to show the recs that the 1st and last didnt match to gov NPI
    'maybe a recordset?
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
Dim temp_results_GOV_Values As New ADODB.Recordset
Dim GOV_Values_Office As New ADODB.Recordset
If npConn.State = adStateOpen Then npConn.Close
Call GOVNPI_Conn

'20180605 - create a temp table for holding the key we want to show
'first
            mainQry = "Drop TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Inbound_No_GOVNPI_Match] "
            x = ExecuteSQL(mainQry, rscol, rsmodal)
            'mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Inbound_No_GOVNPI_Match]( " & _
            '    "[BLI_Key] [bigint] NOT NULL, " & _
            '    "[82_NPI] [varchar](20) NULL) "
            '    '[BLI_Key] [bigint] IDENTITY(1,1) NOT NULL,
'            PRV_Last_name   varchar(35) Checked
'PRV_First_Name  varchar(20) Checked
'PRV_Middle_Name varchar(20) Checked
'PRV_Prefix  varchar(5)  Checked
'PRV_Suffix  varchar(5)  Checked
'PRV_Credential  varchar(20) Checked

'20181113 - this comes up after the showing of offices that did not match the office in the govnpi table
'this was just before us showing the names that did not match
'then this came up after we hit the lazy button on the office recs that did not have an office in govnpi
'20181119 - this one comes up second.
            mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Inbound_No_GOVNPI_Match]( " & _
                "[BLI_Key] [bigint] NOT NULL, " & _
                "[82_NPI] [varchar](20) NULL, " & _
                "[85_Last_Org] [varchar] (50) NULL, " & _
                "PRV_Last_Name [varchar] (50) NULL, " & _
                "PRV_First_Name [varchar] (50) NULL, " & _
                "PRV_Middle_Name [varchar] (50) NULL, " & _
                "PRV_SUffix [varchar] (50) NULL, " & _
                "PRV_Degree [varchar] (10) NULL, " & _
                "GOV_PRV_Last_name   [varchar] (35) NULL, " & _
                "GOV_PRV_First_Name  [varchar] (20) NULL, " & _
                "GOV_PRV_Middle_Name [varchar] (20) NULL, " & _
                "GOV_PRV_Prefix  [varchar] (5) NULL, " & _
                "GOV_PRV_Suffix  [varchar] (5) NULL, " & _
                "GOV_PRV_Credential  [varchar] (20) NULL, " & _
                "Always_Allow [varchar] (1) NOT NULL)   "
                
                'Always_Allow [varchar] (1) NULL
                '"[BLI_Key] [bigint] NOT NULL, " & _
                '"[82_NPI] [varchar](20) NULL) "
            
            x = ExecuteSQL(mainQry, rscol, rsmodal)
            mainQry = "Drop TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Inbound_GOVNPI_Match] "
            x = ExecuteSQL(mainQry, rscol, rsmodal)
            mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Inbound_GOVNPI_Match]( " & _
                "[BLI_Key] [bigint] NOT NULL, " & _
                "[82_NPI] [varchar](20) NULL, " & _
                "[85_Last_Org] [varchar] (50) NULL, " & _
                "PRV_Last_Name [varchar] (50) NULL, " & _
                "PRV_First_Name [varchar] (50) NULL, " & _
                "PRV_Middle_Name [varchar] (50) NULL, " & _
                "PRV_SUffix [varchar] (50) NULL, " & _
                "PRV_Degree [varchar] (10) NULL, " & _
                "GOV_PRV_Last_name   [varchar] (35) NULL, " & _
                "GOV_PRV_First_Name  [varchar] (20) NULL, " & _
                "GOV_PRV_Middle_Name [varchar] (20) NULL, " & _
                "GOV_PRV_Prefix  [varchar] (5) NULL, " & _
                "GOV_PRV_Suffix  [varchar] (5) NULL, " & _
                "GOV_PRV_Credential  [varchar] (20) NULL) "
                '[BLI_Key] [bigint] IDENTITY(1,1) NOT NULL,
            x = ExecuteSQL(mainQry, rscol, rsmodal)
'20180605 - end
If GOVTIN.State = adStateOpen Then GOVTIN.Close
'from gov we will use:
'PRV_Last_name, PRV_First_Name, PRV_Middle_Name, PRV_Suffix, PRV_Credential
'20180809 - adding NPI to this for the office records
mainQry = "select isnull([82_Last_Org],space(0)),isnull([82_First],space(0)),isnull([82_NPI],space(0)),isnull(bli_key,space(0)),isnull([82_middle],space(0)),isnull([82_suffix],space(0)),isnull(prv_degree,space(0)),isnull([85_last_org],space(0)),isnull([NPI],space(0)) from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close

'left(replace(Gov_NPI.dbo.Government_NPI.prv_credential,'.', ''),10)
'mainQry = "select Gov_NPI.dbo.Government_NPI.NPI, Gov_NPI.dbo.Government_NPI.prv_last_name, Gov_NPI.dbo.Government_NPI.prv_first_name, Gov_NPI.dbo.Government_NPI.prv_middle_name, Gov_NPI.dbo.Government_NPI.prv_suffix, Gov_NPI.dbo.Government_NPI.prv_credential " & _

mainQry = "select Gov_NPI.dbo.Government_NPI.NPI, Gov_NPI.dbo.Government_NPI.prv_last_name, Gov_NPI.dbo.Government_NPI.prv_first_name, Gov_NPI.dbo.Government_NPI.prv_middle_name, Gov_NPI.dbo.Government_NPI.prv_suffix, left(replace(Gov_NPI.dbo.Government_NPI.prv_credential,'.', ''),10) " & _
          "from gov_npi.dbo.government_npi " & _
          "where " & _
          "Gov_NPI.dbo.Government_NPI.prv_first_name = '" & GOVTIN(1) & "' and " & _
          "Gov_NPI.dbo.Government_NPI.[prv_last_name] = '" & GOVTIN(0) & "' and " & _
          "gov_npi.dbo.government_npi.npi = '" & GOVTIN(2) & "' "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic

'20210330 - we had an apostrophe in the above govtin(0), could be from full name xref.

'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

SQL = "Insert into " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_GOVNPI_Match (BLI_Key, [82_NPI]) " & _
      "select '" & GOVTIN(3) & "', '" & GOVTIN(2) & "'   "
'      "select '" & GOVTIN(3) & "', '" & GOVTIN(2) & "' where ltrim(rtrim('" & GOVTIN(2) & "')) <> ''  "
      
      x = ExecuteSQL2(SQL, spErr, sqlRow)
      
Else
'else we didnt match on npi AND name
'we dont want to populate where we didnt match, since we want offices and renderings to show.
'20180607 - we did not match on npi and name, so lets get results of just the npi
If temp_results_GOV_Values.State = adStateOpen Then temp_results_GOV_Values.Close

'left(replace(Gov_NPI.dbo.Government_NPI.prv_credential,'.', ''),10)
'mainQry = "select Gov_NPI.dbo.Government_NPI.NPI, Gov_NPI.dbo.Government_NPI.prv_last_name, Gov_NPI.dbo.Government_NPI.prv_first_name, Gov_NPI.dbo.Government_NPI.prv_middle_name, Gov_NPI.dbo.Government_NPI.prv_suffix, Gov_NPI.dbo.Government_NPI.prv_credential " & _

'20190625 - we dont care if the gov
mainQry = "select Gov_NPI.dbo.Government_NPI.NPI, Gov_NPI.dbo.Government_NPI.prv_last_name, Gov_NPI.dbo.Government_NPI.prv_first_name, Gov_NPI.dbo.Government_NPI.prv_middle_name, Gov_NPI.dbo.Government_NPI.prv_suffix, left(replace(Gov_NPI.dbo.Government_NPI.prv_credential,'.', ''),10) " & _
          "from gov_npi.dbo.government_npi " & _
          "where " & _
          "  " & _
          "ltrim(rtrim(Gov_NPI.dbo.Government_NPI.prv_last_name)) <> '' and  " & _
          "gov_npi.dbo.government_npi.npi = '" & GOVTIN(2) & "' "
          '20180810 - we added to get where the gov name <> blank
temp_results_GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic

If Not temp_results_GOV_Values.EOF Then
'If GOV_Values(1) Is Null Or GOV_Values(1) = "" Then
'20200407 - added the ", "'", "")" around the temp_results_GOV_Values(5) below.
    SQL = "Insert into " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match ([85_last_Org],[BLI_Key],[82_NPI], PRV_Last_Name, PRV_First_Name, PRV_Middle_Name , PRV_SUffix ,PRV_Degree ,  GOV_PRV_Last_name, GOV_PRV_First_Name  , GOV_PRV_Middle_Name ,  GOV_PRV_Prefix ,  GOV_PRV_Suffix,  GOV_PRV_Credential, Always_Allow) " & _
      "select '" & Replace(GOVTIN(7), "'", "") & "' , '" & GOVTIN(3) & "', '" & GOVTIN(2) & "' , '" & Replace(GOVTIN(0), "'", "") & "', '" & Replace(GOVTIN(1), "'", "") & "', '" & Replace(GOVTIN(4), "'", "") & "', '" & GOVTIN(5) & "', '" & GOVTIN(6) & "' , '" & Replace(temp_results_GOV_Values(1), "'", "") & "', '" & Replace(temp_results_GOV_Values(2), "'", "") & "', '" & Replace(temp_results_GOV_Values(3), "'", "") & "', '',  '" & temp_results_GOV_Values(4) & "', '" & Replace(temp_results_GOV_Values(5), "'", "") & "', ''       "
'      "select '" & GOVTIN(7) & "' , '" & GOVTIN(3) & "', '" & GOVTIN(2) & "' , '" & GOVTIN(0) & "', '" & GOVTIN(1) & "', '" & GOVTIN(4) & "', '" & GOVTIN(5) & "', '" & GOVTIN(6) & "' , '" & temp_results_GOV_Values(1) & "', '" & temp_results_GOV_Values(2) & "', '" & temp_results_GOV_Values(3) & "', '',  '" & temp_results_GOV_Values(4) & "', '" & temp_results_GOV_Values(5) & "', ''       "

'      "select '" & GOVTIN(7) & "' , '" & GOVTIN(3) & "', '" & GOVTIN(2) & "' , '" & GOVTIN(0) & "', '" & GOVTIN(1) & "', '" & GOVTIN(4) & "', , '" & GOVTIN(5) & "', , '" & GOVTIN(6) & "' , '', '', '', '', , '', ''       "
'      "select '" & GOVTIN(3) & "', '" & GOVTIN(2) & "' where ltrim(rtrim('" & GOVTIN(2) & "')) <> ''  "
      x = ExecuteSQL2(SQL, spErr, sqlRow)
Else
'we need to replace any apostrophe with blanks in office and names Replace(strTemp, "'", "")
'20180810, these cases we are doing offices, so instead of  '" & GOVTIN(2) & "' we will use  '" & GOVTIN(8) & "'
    
'20190625 - we were inserting with the 85 NPI if no luck
'    SQL = "Insert into " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match ([85_last_Org],[BLI_Key],[82_NPI], PRV_Last_Name, PRV_First_Name, PRV_Middle_Name , PRV_SUffix ,PRV_Degree ,  GOV_PRV_Last_name, GOV_PRV_First_Name  , GOV_PRV_Middle_Name ,  GOV_PRV_Prefix ,  GOV_PRV_Suffix,  GOV_PRV_Credential, Always_Allow) " & _
      "select '" & Replace(GOVTIN(7), "'", "") & "' , '" & GOVTIN(3) & "', '" & GOVTIN(8) & "' , '" & Replace(GOVTIN(0), "'", "") & "', '" & Replace(GOVTIN(1), "'", "") & "', '" & Replace(GOVTIN(4), "'", "") & "', '" & GOVTIN(5) & "', '" & GOVTIN(6) & "' , '', '', '', '' , '', '', ''       "
    SQL = "Insert into " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match ([85_last_Org],[BLI_Key],[82_NPI], PRV_Last_Name, PRV_First_Name, PRV_Middle_Name , PRV_SUffix ,PRV_Degree ,  GOV_PRV_Last_name, GOV_PRV_First_Name  , GOV_PRV_Middle_Name ,  GOV_PRV_Prefix ,  GOV_PRV_Suffix,  GOV_PRV_Credential, Always_Allow) " & _
      "select '" & Replace(GOVTIN(7), "'", "") & "' , '" & GOVTIN(3) & "', '" & GOVTIN(2) & "' , '" & Replace(GOVTIN(0), "'", "") & "', '" & Replace(GOVTIN(1), "'", "") & "', '" & Replace(GOVTIN(4), "'", "") & "', '" & GOVTIN(5) & "', '" & GOVTIN(6) & "' , '', '', '', '' , '', '', ''       "
      
      
      
      
      '"select '" & GOVTIN(7) & "' , '" & GOVTIN(3) & "', '" & GOVTIN(2) & "' , '" & GOVTIN(0) & "', '" & GOVTIN(1) & "', '" & GOVTIN(4) & "', '" & GOVTIN(5) & "', '" & GOVTIN(6) & "' , '', '', '', '' , '', '', ''       "

'      "select '" & GOVTIN(7) & "' , '" & GOVTIN(3) & "', '" & GOVTIN(2) & "' , '" & GOVTIN(0) & "', '" & GOVTIN(1) & "', '" & GOVTIN(4) & "', , '" & GOVTIN(5) & "', , '" & GOVTIN(6) & "' , '" & GOV_Values(1) & "', '" & GOV_Values(2) & "', '" & GOV_Values(3) & "', '', , '" & GOV_Values(4) & "', '" & GOV_Values(5) & "'       "
'      "select '" & GOVTIN(3) & "', '" & GOVTIN(2) & "' where ltrim(rtrim('" & GOVTIN(2) & "')) <> ''  "
      x = ExecuteSQL2(SQL, spErr, sqlRow)
End If
End If

'GOVTIN.MoveNext
'Wend


'20180809 - Gerard asked we do offices to GOVNPI also
'we need to move the govtin.movenext and the wend to below this
'Gov_NPI.dbo.Government_NPI.prv_offname = '" & GOVTIN(7) & "' and
If GOV_Values_Office.State = adStateOpen Then GOV_Values_Office.Close

'20180928 - added the 4 apostrophes to get rid of single apostrophe when reading in
'20181018 - was just the 4 apostrophes in offname
'mainQry = "select Gov_NPI.dbo.Government_NPI.NPI, ltrim(rtrim(replace(replace(replace(replace(replace(replace(replace(replace(replace(Gov_NPI.dbo.Government_NPI.prv_offname,'''',''),'.',''),' LLC',''),' INC',''),' LLP',''),' PLLC',''),' PC',''),' LTD','') ,',',''))) " & _
          "from gov_npi.dbo.government_npi " & _
          "where " & _
          " " & _
          "ltrim(rtrim(Gov_NPI.dbo.Government_NPI.[prv_last_name])) = '' and " & _
          "gov_npi.dbo.government_npi.npi = '" & GOVTIN(8) & "' "
'GOV_Values_Office.Open mainQry, npConn, adOpenStatic, adLockOptimistic
 
'If Not GOV_Values_Office.EOF Then
'GOV_Values_Office(1) = Replace(GOV_Values_Office(1), "'", "")
'SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match  " & _
      " " & _
      "where [82_NPI] = '" & GOVTIN(8) & "' and " & _
      " [85_last_org] = '" & GOV_Values_Office(1) & "' "
'x = ExecuteSQL2(SQL, spErr, sqlRow)
'End If
'20180809 - end


GOVTIN.MoveNext
Wend

'20180626 - we will need to delete from our table, where we have always allow marked with a "Y" in the table_full_name_xref
'Stop
'we wont have any yet. just 1 in testing
'this does where we've previously made a name x-ref
'SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match " & _
      "from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match join " & _
      "surehit.dbo.Table_Full_Name_Xref b on " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.[82_NPI] = b.[82_NPI] " & _
      "and (" & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.prv_last_name = b.Outbound_Last_Name " & _
      "and " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.PRV_First_Name = b.outbound_First_Name) " & _
      "or (" & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.prv_last_name = b.inbound_Last_Name " & _
      "and " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.PRV_First_Name = b.inbound_First_Name) " & _
      "where b.always_allow = 'Y' "
'x = ExecuteSQL2(SQL, spErr, sqlRow)
SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match " & _
      "from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match join " & _
      "surehit.dbo.Table_Full_Name_Xref b on " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.[82_NPI] = b.[82_NPI] " & _
      "and ((" & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.prv_last_name = b.Outbound_Last_Name " & _
      "and " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.PRV_First_Name = b.outbound_First_Name) " & _
      "or (" & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.prv_last_name = b.inbound_Last_Name " & _
      "and " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.PRV_First_Name = b.inbound_First_Name)) " & _
      "where b.always_allow = 'Y' "
x = ExecuteSQL2(SQL, spErr, sqlRow)
'Stop
'20180626 - end removal of always allowed

'20180919 - lets delete where the name and NPI match

'20180919 - end

'20180712 - lets delete our dups
SQL = "delete From " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match " & _
      "WHERE (BLI_Key not IN ( " & _
      "SELECT MIN(BLI_Key) AS bli_key " & _
      "FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match AS Temp_Table_Inbound_No_GOVNPI_Match_1 " & _
      "GROUP BY [85_Last_Org], PRV_Last_Name, PRV_First_Name, PRV_Middle_Name, PRV_SUffix, PRV_Degree)) "
x = ExecuteSQL2(SQL, spErr, sqlRow)
'20180712 - done deleting dups

'20180812 - lets delete our Offices with a "Y"
'20181018 - we are not showing offices here, so we dont need this.
'SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match join " & _
      "surehit.dbo.Office_Xref b on " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.[82_NPI] = b.[NPI] " & _
      "and " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.[85_last_org] = b.Office_In " & _
      "where b.always_allow = 'Y' "
'x = ExecuteSQL2(SQL, spErr, sqlRow)
'Stop

'20181018 - lets delete our recs where our office equals the adjusted offices
'nevermind, we dont need this here, since our table does not have the gov_prvoffice field
'SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match " & _
      "WHERE (" & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.[85_Last_Org] = " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.GOV_PRVOFFICE) "
'x = ExecuteSQL2(SQL, spErr, sqlRow)
'20181018 - end

If flgShowAgain = "N" Or flgProcessAgain = "N" Then
'Exit Sub
End If
'20180812 - done deleting our Offices with a "Y"

''20180810 - if we dont have any recs then dont show the table:
'    mainQry = "Select count(bli_key) from  " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match "
'    x = ExecuteSQL(mainQry, rscol, rsmodal)
'    If Trim(rscol(0, 0)) = 0 Then
'    Exit Sub
'    'Call cmdCloseView_Click
'        Unload frmKeywords
'        viewTable = ""
'        GoTo WeHaveNothingToShow
'    End If
''20180810 - end

End Function

Function PopulateTablePriorToKeywords_Office()
Dim x, nRows
Dim SQL As String
    'SQL = "SELECT [85_Last_Org],[82_Last_Org],[82_First],[82_Middle],[82_Suffix],PRV_Degree, ZP4_Addr1, Zp4_Addr2, Zp4_City, Zp4_State, Zp4_Zip, Zp4_Zip4, ZP4_Addr1_FA, ZP4_leftovers_FA, Zp4_City_FA, Zp4_State_FA, Zp4_Zip_FA, Zp4_Zip4_FA FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & strSort
    '20180605 - we only want to show the recs that the 1st and last didnt match to gov NPI
    'maybe a recordset?
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
Dim temp_results_GOV_Values As New ADODB.Recordset
Dim GOV_Values_Office As New ADODB.Recordset
If npConn.State = adStateOpen Then npConn.Close
Call GOVNPI_Conn

'20180605 - create a temp table for holding the key we want to show
'first
            mainQry = "Drop TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Inbound_No_GOVNPI_Match] "
            x = ExecuteSQL(mainQry, rscol, rsmodal)
            'mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Inbound_No_GOVNPI_Match]( " & _
            '    "[BLI_Key] [bigint] NOT NULL, " & _
            '    "[82_NPI] [varchar](20) NULL) "
            '    '[BLI_Key] [bigint] IDENTITY(1,1) NOT NULL,
'            PRV_Last_name   varchar(35) Checked
'PRV_First_Name  varchar(20) Checked
'PRV_Middle_Name varchar(20) Checked
'PRV_Prefix  varchar(5)  Checked
'PRV_Suffix  varchar(5)  Checked
'PRV_Credential  varchar(20) Checked
'20181119 - this came up first, then showed us offices that didnt not have same office name with 85_NPI
'title says "a listing of Billing Offices"
            mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Inbound_No_GOVNPI_Match]( " & _
                "[BLI_Key] [bigint] NOT NULL, " & _
                "[82_NPI] [varchar](20) NULL, " & _
                "[85_Last_Org] [varchar] (50) NULL, " & _
                "PRV_Last_Name [varchar] (50) NULL, " & _
                "PRV_First_Name [varchar] (50) NULL, " & _
                "PRV_Middle_Name [varchar] (50) NULL, " & _
                "PRV_SUffix [varchar] (50) NULL, " & _
                "PRV_Degree [varchar] (10) NULL, " & _
                "GOV_PRVOFFICE [varchar] (100) NULL, " & _
                "GOV_PRV_Last_name   [varchar] (35) NULL, " & _
                "GOV_PRV_First_Name  [varchar] (20) NULL, " & _
                "GOV_PRV_Middle_Name [varchar] (20) NULL, " & _
                "GOV_PRV_Prefix  [varchar] (5) NULL, " & _
                "GOV_PRV_Suffix  [varchar] (5) NULL, " & _
                "GOV_PRV_Credential  [varchar] (20) NULL, " & _
                "Always_Allow [varchar] (1) NOT NULL)   "
                
                'Always_Allow [varchar] (1) NULL
                '"[BLI_Key] [bigint] NOT NULL, " & _
                '"[82_NPI] [varchar](20) NULL) "
            
            x = ExecuteSQL(mainQry, rscol, rsmodal)
            mainQry = "Drop TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Inbound_GOVNPI_Match] "
            x = ExecuteSQL(mainQry, rscol, rsmodal)
            mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Inbound_GOVNPI_Match]( " & _
                "[BLI_Key] [bigint] NOT NULL, " & _
                "[82_NPI] [varchar](20) NULL, " & _
                "[85_Last_Org] [varchar] (50) NULL, " & _
                "PRV_Last_Name [varchar] (50) NULL, " & _
                "PRV_First_Name [varchar] (50) NULL, " & _
                "PRV_Middle_Name [varchar] (50) NULL, " & _
                "PRV_SUffix [varchar] (50) NULL, " & _
                "PRV_Degree [varchar] (10) NULL, " & _
                "GOV_PRVOFFICE [varchar] (100) NULL, " & _
                "GOV_PRV_Last_name   [varchar] (35) NULL, " & _
                "GOV_PRV_First_Name  [varchar] (20) NULL, " & _
                "GOV_PRV_Middle_Name [varchar] (20) NULL, " & _
                "GOV_PRV_Prefix  [varchar] (5) NULL, " & _
                "GOV_PRV_Suffix  [varchar] (5) NULL, " & _
                "GOV_PRV_Credential  [varchar] (20) NULL) "
                '[BLI_Key] [bigint] IDENTITY(1,1) NOT NULL,
            x = ExecuteSQL(mainQry, rscol, rsmodal)
'20180605 - end
If GOVTIN.State = adStateOpen Then GOVTIN.Close
'from gov we will use:
'PRV_Last_name, PRV_First_Name, PRV_Middle_Name, PRV_Suffix, PRV_Credential
'20180809 - adding NPI to this for the office records

'20190708 - comment out:
'mainQry = "select isnull([82_Last_Org],space(0)),isnull([82_First],space(0)),isnull([NPI],space(0)), isnull(bli_key,space(0)), isnull([82_middle],space(0)), isnull([82_suffix],space(0)), isnull(prv_degree,space(0)), isnull([85_last_org],space(0)), isnull([NPI],space(0)) from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers "
 mainQry = "select isnull([82_Last_Org],space(0)),isnull([82_First],space(0)),isnull([NPI],space(0)), isnull(bli_key,space(0)), isnull([82_middle],space(0)), isnull([82_suffix],space(0)), isnull(prv_degree,space(0)), isnull([85_last_org],space(0)), isnull([NPI],space(0)), " & _
          "isnull([zp4_state],space(0)), isnull([zp4_city],space(0)),isnull([zp4_state_fa],space(0)), isnull([zp4_city_fa],space(0))" & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close

'left(replace(Gov_NPI.dbo.Government_NPI.prv_credential,'.', ''),10)
'mainQry = "select Gov_NPI.dbo.Government_NPI.NPI, Gov_NPI.dbo.Government_NPI.prv_last_name, Gov_NPI.dbo.Government_NPI.prv_first_name, Gov_NPI.dbo.Government_NPI.prv_middle_name, Gov_NPI.dbo.Government_NPI.prv_suffix, Gov_NPI.dbo.Government_NPI.prv_credential " & _


'mainQry = "select Gov_NPI.dbo.Government_NPI.NPI, Gov_NPI.dbo.Government_NPI.prv_last_name, Gov_NPI.dbo.Government_NPI.prv_first_name, Gov_NPI.dbo.Government_NPI.prv_middle_name, Gov_NPI.dbo.Government_NPI.prv_suffix, left(replace(Gov_NPI.dbo.Government_NPI.prv_credential,'.', ''),10), ltrim(rtrim(replace(replace(replace(replace(replace(replace(replace(replace(replace(Gov_NPI.dbo.Government_NPI.prv_offname,'''',''),'.',''),' LLC',''),' INC',''),' PLLC',''),' LLP',''),' PC',''),' LTD','') ,',',''))) " & _
          "from gov_npi.dbo.government_npi " & _
          "where " & _
          "  " & _
          "Gov_NPI.dbo.Government_NPI.[prv_offname] = '" & GOVTIN(7) & "' and " & _
          "gov_npi.dbo.government_npi.npi = '" & GOVTIN(2) & "' "
mainQry = "select Gov_NPI.dbo.Government_NPI.NPI, Gov_NPI.dbo.Government_NPI.prv_last_name, Gov_NPI.dbo.Government_NPI.prv_first_name, Gov_NPI.dbo.Government_NPI.prv_middle_name, Gov_NPI.dbo.Government_NPI.prv_suffix, left(replace(Gov_NPI.dbo.Government_NPI.prv_credential,'.', ''),10), ltrim(rtrim(replace(replace(replace(replace(replace(replace(replace(replace(replace(Gov_NPI.dbo.Government_NPI.bli_offname,'''',''),'.',''),' LLC',''),' INC',''),' PLLC',''),' LLP',''),' PC',''),' LTD','') ,',',''))) " & _
          "from gov_npi.dbo.government_npi " & _
          "where " & _
          "  " & _
          "Gov_NPI.dbo.Government_NPI.[bli_offname] = '" & GOVTIN(7) & "' and " & _
          "gov_npi.dbo.government_npi.npi = '" & GOVTIN(2) & "' "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic

'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

SQL = "Insert into " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_GOVNPI_Match (BLI_Key, [82_NPI], [85_last_org]) " & _
      "select '" & GOVTIN(3) & "', '" & GOVTIN(2) & "', '" & GOVTIN(7) & "'   "
'      "select '" & GOVTIN(3) & "', '" & GOVTIN(2) & "' where ltrim(rtrim('" & GOVTIN(2) & "')) <> ''  "
      
      x = ExecuteSQL2(SQL, spErr, sqlRow)
      
Else
'we dont want to populate where we didnt match, since we want offices and renderings to show.
'20180607 - we did not match on npi and name, so lets get results of just the npi
If temp_results_GOV_Values.State = adStateOpen Then temp_results_GOV_Values.Close

'left(replace(Gov_NPI.dbo.Government_NPI.prv_credential,'.', ''),10)
'mainQry = "select Gov_NPI.dbo.Government_NPI.NPI, Gov_NPI.dbo.Government_NPI.prv_last_name, Gov_NPI.dbo.Government_NPI.prv_first_name, Gov_NPI.dbo.Government_NPI.prv_middle_name, Gov_NPI.dbo.Government_NPI.prv_suffix, Gov_NPI.dbo.Government_NPI.prv_credential " & _

'20181018 - this was just 4 quotes
'mainQry = "select distinct Gov_NPI.dbo.Government_NPI.NPI, Gov_NPI.dbo.Government_NPI.prv_last_name, Gov_NPI.dbo.Government_NPI.prv_first_name, Gov_NPI.dbo.Government_NPI.prv_middle_name, Gov_NPI.dbo.Government_NPI.prv_suffix, left(replace(Gov_NPI.dbo.Government_NPI.prv_credential,'.', ''),10), ltrim(rtrim(replace(replace(replace(replace(replace(replace(replace(replace(replace(Gov_NPI.dbo.Government_NPI.prv_offname,'''',''),'.',''),' LLC',''),' INC',''),' PLLC',''),' LLC',''),' PC',''),' LTD','') ,',',''))) " & _
          "from gov_npi.dbo.government_npi " & _
          "where " & _
          "  " & _
          "ltrim(rtrim(Gov_NPI.dbo.Government_NPI.prv_offname)) <> '' and  " & _
          "gov_npi.dbo.government_npi.npi = '" & GOVTIN(2) & "' "
          '20180810 - we added to get where the gov name <> blank
          
'20190708
'if we have a blank office, we want to check to see if either of the city/state match
'"prv_mailing_city, prv_mailing_state, prv_location_city, prv_location_state " & _

If Len(Replace(GOVTIN(7), "'", "")) = 0 Then
'mainQry = "select Gov_NPI.dbo.Government_NPI.NPI, Gov_NPI.dbo.Government_NPI.prv_last_name, Gov_NPI.dbo.Government_NPI.prv_first_name, Gov_NPI.dbo.Government_NPI.prv_middle_name, Gov_NPI.dbo.Government_NPI.prv_suffix, Gov_NPI.dbo.Government_NPI.prv_credential " & _

'mainQry = "select Gov_NPI.dbo.Government_NPI.NPI, Gov_NPI.dbo.Government_NPI.prv_last_name, Gov_NPI.dbo.Government_NPI.prv_first_name, Gov_NPI.dbo.Government_NPI.prv_middle_name, Gov_NPI.dbo.Government_NPI.prv_suffix, left(replace(Gov_NPI.dbo.Government_NPI.prv_credential,'.', ''),10), ltrim(rtrim(replace(replace(replace(replace(replace(replace(replace(replace(replace(Gov_NPI.dbo.Government_NPI.prv_offname,'''',''),'.',''),' LLC',''),' INC',''),' PLLC',''),' LLC',''),' PC',''),' LTD','') ,',',''))) " & _
          " " & _
          "from gov_npi.dbo.government_npi " & _
          "where " & _
          "  " & _
          "  " & _
          "ltrim(rtrim(Gov_NPI.dbo.Government_NPI.prv_offname)) <> '' and  " & _
          "gov_npi.dbo.government_npi.npi = '" & GOVTIN(2) & "' and " & _
          "((gov_npi.dbo.government_npi.prv_mailing_city = '" & GOVTIN(10) & "' and gov_npi.dbo.government_npi.prv_mailing_state = '" & GOVTIN(9) & "') or " & _
          "(gov_npi.dbo.government_npi.prv_location_city = '" & GOVTIN(12) & "' and gov_npi.dbo.government_npi.prv_location_state = '" & GOVTIN(11) & "'))"
mainQry = "select Gov_NPI.dbo.Government_NPI.NPI, Gov_NPI.dbo.Government_NPI.prv_last_name, Gov_NPI.dbo.Government_NPI.prv_first_name, Gov_NPI.dbo.Government_NPI.prv_middle_name, Gov_NPI.dbo.Government_NPI.prv_suffix, left(replace(Gov_NPI.dbo.Government_NPI.prv_credential,'.', ''),10), ltrim(rtrim(replace(replace(replace(replace(replace(replace(replace(replace(replace(Gov_NPI.dbo.Government_NPI.bli_offname,'''',''),'.',''),' LLC',''),' INC',''),' PLLC',''),' LLC',''),' PC',''),' LTD','') ,',',''))) " & _
          " " & _
          "from gov_npi.dbo.government_npi " & _
          "where " & _
          "  " & _
          "  " & _
          "ltrim(rtrim(Gov_NPI.dbo.Government_NPI.bli_offname)) <> '' and  " & _
          "gov_npi.dbo.government_npi.npi = '" & GOVTIN(2) & "' and " & _
          "((gov_npi.dbo.government_npi.prv_mailing_city = '" & GOVTIN(10) & "' and gov_npi.dbo.government_npi.prv_mailing_state = '" & GOVTIN(9) & "') or " & _
          "(gov_npi.dbo.government_npi.prv_location_city = '" & GOVTIN(12) & "' and gov_npi.dbo.government_npi.prv_location_state = '" & GOVTIN(11) & "'))"
Else
'mainQry = "select Gov_NPI.dbo.Government_NPI.NPI, Gov_NPI.dbo.Government_NPI.prv_last_name, Gov_NPI.dbo.Government_NPI.prv_first_name, Gov_NPI.dbo.Government_NPI.prv_middle_name, Gov_NPI.dbo.Government_NPI.prv_suffix, Gov_NPI.dbo.Government_NPI.prv_credential, " & _
          "prv_mailing_city, prv_mailing_state, prv_location_city, prv_location_state " & _
          "from gov_npi.dbo.government_npi " & _
          "where " & _
          "  " & _
          "  " & _
          "gov_npi.dbo.government_npi.npi = '" & GOVTIN(2) & "' "

'mainQry = "select distinct Gov_NPI.dbo.Government_NPI.NPI, Gov_NPI.dbo.Government_NPI.prv_last_name, Gov_NPI.dbo.Government_NPI.prv_first_name, Gov_NPI.dbo.Government_NPI.prv_middle_name, Gov_NPI.dbo.Government_NPI.prv_suffix, left(replace(Gov_NPI.dbo.Government_NPI.prv_credential,'.', ''),10), ltrim(rtrim(replace(replace(replace(replace(replace(replace(replace(replace(replace(Gov_NPI.dbo.Government_NPI.prv_offname,'''',''),'.',''),' LLC',''),' INC',''),' PLLC',''),' LLC',''),' PC',''),' LTD','') ,',',''))) " & _
          "from gov_npi.dbo.government_npi " & _
          "where " & _
          "  " & _
          "ltrim(rtrim(Gov_NPI.dbo.Government_NPI.prv_offname)) <> '' and  " & _
          "gov_npi.dbo.government_npi.npi = '" & GOVTIN(2) & "' "
mainQry = "select distinct Gov_NPI.dbo.Government_NPI.NPI, Gov_NPI.dbo.Government_NPI.prv_last_name, Gov_NPI.dbo.Government_NPI.prv_first_name, Gov_NPI.dbo.Government_NPI.prv_middle_name, Gov_NPI.dbo.Government_NPI.prv_suffix, left(replace(Gov_NPI.dbo.Government_NPI.prv_credential,'.', ''),10), ltrim(rtrim(replace(replace(replace(replace(replace(replace(replace(replace(replace(Gov_NPI.dbo.Government_NPI.bli_offname,'''',''),'.',''),' LLC',''),' INC',''),' PLLC',''),' LLC',''),' PC',''),' LTD','') ,',',''))) " & _
          "from gov_npi.dbo.government_npi " & _
          "where " & _
          "  " & _
          "ltrim(rtrim(Gov_NPI.dbo.Government_NPI.bli_offname)) <> '' and  " & _
          "gov_npi.dbo.government_npi.npi = '" & GOVTIN(2) & "' "
          
          '20180810 - we added to get where the gov name <> blank
End If
temp_results_GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic

If Not temp_results_GOV_Values.EOF Then
'If GOV_Values(1) Is Null Or GOV_Values(1) = "" Then
    SQL = "Insert into " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match ([85_last_Org],[BLI_Key],[82_NPI], PRV_Last_Name, PRV_First_Name, PRV_Middle_Name , PRV_SUffix ,PRV_Degree ,  GOV_PRV_Last_name, GOV_PRV_First_Name  , GOV_PRV_Middle_Name ,  GOV_PRV_Prefix ,  GOV_PRV_Suffix,  GOV_PRV_Credential, Always_Allow, GOV_PRVOFFICE) " & _
      "select '" & Replace(GOVTIN(7), "'", "") & "' , '" & GOVTIN(3) & "', '" & GOVTIN(2) & "' , '" & Replace(GOVTIN(0), "'", "") & "', '" & Replace(GOVTIN(1), "'", "") & "', '" & Replace(GOVTIN(4), "'", "") & "', '" & GOVTIN(5) & "', '" & GOVTIN(6) & "' , '" & Replace(temp_results_GOV_Values(1), "'", "") & "', '" & Replace(temp_results_GOV_Values(2), "'", "") & "', '" & Replace(temp_results_GOV_Values(3), "'", "") & "', '',  '" & temp_results_GOV_Values(4) & "', '" & temp_results_GOV_Values(5) & "', '', '" & temp_results_GOV_Values(6) & "'       "
'      "select '" & GOVTIN(7) & "' , '" & GOVTIN(3) & "', '" & GOVTIN(2) & "' , '" & GOVTIN(0) & "', '" & GOVTIN(1) & "', '" & GOVTIN(4) & "', '" & GOVTIN(5) & "', '" & GOVTIN(6) & "' , '" & temp_results_GOV_Values(1) & "', '" & temp_results_GOV_Values(2) & "', '" & temp_results_GOV_Values(3) & "', '',  '" & temp_results_GOV_Values(4) & "', '" & temp_results_GOV_Values(5) & "', ''       "

'      "select '" & GOVTIN(7) & "' , '" & GOVTIN(3) & "', '" & GOVTIN(2) & "' , '" & GOVTIN(0) & "', '" & GOVTIN(1) & "', '" & GOVTIN(4) & "', , '" & GOVTIN(5) & "', , '" & GOVTIN(6) & "' , '', '', '', '', , '', ''       "
'      "select '" & GOVTIN(3) & "', '" & GOVTIN(2) & "' where ltrim(rtrim('" & GOVTIN(2) & "')) <> ''  "
      x = ExecuteSQL2(SQL, spErr, sqlRow)
Else
'20181015 - we do not have an office name for that npi, so we are going to skip it
''we need to replace any apostrophe with blanks in office and names Replace(strTemp, "'", "")
''20180810, these cases we are doing offices, so instead of  '" & GOVTIN(2) & "' we will use  '" & GOVTIN(8) & "'
'    SQL = "Insert into " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match ([85_last_Org],[BLI_Key],[82_NPI], PRV_Last_Name, PRV_First_Name, PRV_Middle_Name , PRV_SUffix ,PRV_Degree ,  GOV_PRV_Last_name, GOV_PRV_First_Name  , GOV_PRV_Middle_Name ,  GOV_PRV_Prefix ,  GOV_PRV_Suffix,  GOV_PRV_Credential, Always_Allow, GOV_PRVOFFICE) " & _
'      "select '" & Replace(GOVTIN(7), "'", "") & "' , '" & GOVTIN(3) & "', '" & GOVTIN(8) & "' , '" & Replace(GOVTIN(0), "'", "") & "', '" & Replace(GOVTIN(1), "'", "") & "', '" & Replace(GOVTIN(4), "'", "") & "', '" & GOVTIN(5) & "', '" & GOVTIN(6) & "' , '', '', '', '' , '', '', '" & temp_results_GOV_Values(6) & "'       "
'      '"select '" & GOVTIN(7) & "' , '" & GOVTIN(3) & "', '" & GOVTIN(2) & "' , '" & GOVTIN(0) & "', '" & GOVTIN(1) & "', '" & GOVTIN(4) & "', '" & GOVTIN(5) & "', '" & GOVTIN(6) & "' , '', '', '', '' , '', '', ''       "
'
''      "select '" & GOVTIN(7) & "' , '" & GOVTIN(3) & "', '" & GOVTIN(2) & "' , '" & GOVTIN(0) & "', '" & GOVTIN(1) & "', '" & GOVTIN(4) & "', , '" & GOVTIN(5) & "', , '" & GOVTIN(6) & "' , '" & GOV_Values(1) & "', '" & GOV_Values(2) & "', '" & GOV_Values(3) & "', '', , '" & GOV_Values(4) & "', '" & GOV_Values(5) & "'       "
''      "select '" & GOVTIN(3) & "', '" & GOVTIN(2) & "' where ltrim(rtrim('" & GOVTIN(2) & "')) <> ''  "
'      x = ExecuteSQL2(SQL, spErr, sqlRow)
End If
End If

'GOVTIN.MoveNext
'Wend


'20180809 - Gerard asked we do offices to GOVNPI also
'we need to move the govtin.movenext and the wend to below this
'Gov_NPI.dbo.Government_NPI.prv_offname = '" & GOVTIN(7) & "' and
If GOV_Values_Office.State = adStateOpen Then GOV_Values_Office.Close

'20181015 - i dont think we care
''20180928 - added the 4 apostrophes to get rid of single apostrophe when reading in
'mainQry = "select Gov_NPI.dbo.Government_NPI.NPI, replace(Gov_NPI.dbo.Government_NPI.prv_offname,'''','') " & _
'          "from gov_npi.dbo.government_npi " & _
'          "where " & _
'          " " & _
'          "ltrim(rtrim(Gov_NPI.dbo.Government_NPI.[prv_offname])) = '' and " & _
'          "gov_npi.dbo.government_npi.npi = '" & GOVTIN(8) & "' "
'GOV_Values_Office.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'
'If Not GOV_Values_Office.EOF Then
''GOV_Values_Office(1) = Replace(GOV_Values_Office(1), "'", "")
'SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match  " & _
'      " " & _
'      "where [82_NPI] = '" & GOVTIN(8) & "' and " & _
'      " [85_last_org] = '" & GOV_Values_Office(1) & "' "
'x = ExecuteSQL2(SQL, spErr, sqlRow)
'End If
'20180809 - end
'20181015 - end

GOVTIN.MoveNext
Wend

'20180626 - we will need to delete from our table, where we have always allow marked with a "Y" in the table_full_name_xref
'Stop
'we wont have any yet. just 1 in testing
'this does where we've previously made a name x-ref
SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match " & _
      "from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match join " & _
      "surehit.dbo.Office_Xref b on " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.[82_NPI] = b.[NPI] " & _
      "and  " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.[85_last_org] = b.Office_in " & _
      "  " & _
      "  " & _
      "  " & _
      "where b.always_allow = 'Y' "
x = ExecuteSQL2(SQL, spErr, sqlRow)
'Stop
'20180626 - end removal of always allowed

'20180919 - lets delete where the name and NPI match

'20180919 - end

'20180712 - lets delete our dups
SQL = "delete From " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match " & _
      "WHERE (BLI_Key not IN ( " & _
      "SELECT MIN(BLI_Key) AS bli_key " & _
      "FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match AS Temp_Table_Inbound_No_GOVNPI_Match_1 " & _
      "GROUP BY [85_Last_Org], [82_NPI])) "
x = ExecuteSQL2(SQL, spErr, sqlRow)
'20180712 - done deleting dups

'20180812 - lets delete our Offices with a "Y"
SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match join " & _
      "surehit.dbo.Office_Xref b on " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.[82_NPI] = b.[NPI] " & _
      "and " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.[85_last_org] = b.Office_In " & _
      "where b.always_allow = 'Y' "
x = ExecuteSQL2(SQL, spErr, sqlRow)
'Stop

'20181018 - lets delete our recs where our office equals the adjusted offices
SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match " & _
      "WHERE (" & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.[85_Last_Org] = " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.GOV_PRVOFFICE) "
x = ExecuteSQL2(SQL, spErr, sqlRow)
'20181018 - end
If flgShowAgain = "N" Or flgProcessAgain = "N" Then
'Exit Sub
End If
'20180812 - done deleting our Offices with a "Y"

''20180810 - if we dont have any recs then dont show the table:
'    mainQry = "Select count(bli_key) from  " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match "
'    x = ExecuteSQL(mainQry, rscol, rsmodal)
'    If Trim(rscol(0, 0)) = 0 Then
'    Exit Sub
'    'Call cmdCloseView_Click
'        Unload frmKeywords
'        viewTable = ""
'        GoTo WeHaveNothingToShow
'    End If
''20180810 - end

End Function
Function PopulateTablePriorToKeywords_Office_No_GOV()
Dim x, nRows
Dim SQL As String
    'SQL = "SELECT [85_Last_Org],[82_Last_Org],[82_First],[82_Middle],[82_Suffix],PRV_Degree, ZP4_Addr1, Zp4_Addr2, Zp4_City, Zp4_State, Zp4_Zip, Zp4_Zip4, ZP4_Addr1_FA, ZP4_leftovers_FA, Zp4_City_FA, Zp4_State_FA, Zp4_Zip_FA, Zp4_Zip4_FA FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & strSort
    '20180605 - we only want to show the recs that the 1st and last didnt match to gov NPI
    'maybe a recordset?
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
Dim temp_results_GOV_Values As New ADODB.Recordset
Dim GOV_Values_Office As New ADODB.Recordset
If npConn.State = adStateOpen Then npConn.Close
Call GOVNPI_Conn

'20180605 - create a temp table for holding the key we want to show
'first
            mainQry = "Drop TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Inbound_No_GOVNPI_Match] "
            x = ExecuteSQL(mainQry, rscol, rsmodal)

'20181113 - this came up after we showed the rendering names that did not match
'20181119 - this came up 3rd.  we just showed rendering that didnt match.  We have hit lazy button on all screens
'the form that is now being shown is the offices not in govnpi
'title says "A listing of offices..."
            mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Inbound_No_GOVNPI_Match]( " & _
                "[BLI_Key] [bigint] NOT NULL, " & _
                "[82_NPI] [varchar](20) NULL, " & _
                "[85_Last_Org] [varchar] (50) NULL, " & _
                "PRV_Last_Name [varchar] (50) NULL, " & _
                "PRV_First_Name [varchar] (50) NULL, " & _
                "PRV_Middle_Name [varchar] (50) NULL, " & _
                "PRV_SUffix [varchar] (50) NULL, " & _
                "PRV_Degree [varchar] (10) NULL, " & _
                "GOV_PRVOFFICE [varchar] (100) NULL, " & _
                "GOV_PRV_Last_name   [varchar] (35) NULL, " & _
                "GOV_PRV_First_Name  [varchar] (20) NULL, " & _
                "GOV_PRV_Middle_Name [varchar] (20) NULL, " & _
                "GOV_PRV_Prefix  [varchar] (5) NULL, " & _
                "GOV_PRV_Suffix  [varchar] (5) NULL, " & _
                "GOV_PRV_Credential  [varchar] (20) NULL, " & _
                "Always_Allow [varchar] (1) NOT NULL)   "
                
            x = ExecuteSQL(mainQry, rscol, rsmodal)
            mainQry = "Drop TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Inbound_GOVNPI_Match] "
            x = ExecuteSQL(mainQry, rscol, rsmodal)
            mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Table_Inbound_GOVNPI_Match]( " & _
                "[BLI_Key] [bigint] NOT NULL, " & _
                "[82_NPI] [varchar](20) NULL, " & _
                "[85_Last_Org] [varchar] (50) NULL, " & _
                "PRV_Last_Name [varchar] (50) NULL, " & _
                "PRV_First_Name [varchar] (50) NULL, " & _
                "PRV_Middle_Name [varchar] (50) NULL, " & _
                "PRV_SUffix [varchar] (50) NULL, " & _
                "PRV_Degree [varchar] (10) NULL, " & _
                "GOV_PRVOFFICE [varchar] (100) NULL, " & _
                "GOV_PRV_Last_name   [varchar] (35) NULL, " & _
                "GOV_PRV_First_Name  [varchar] (20) NULL, " & _
                "GOV_PRV_Middle_Name [varchar] (20) NULL, " & _
                "GOV_PRV_Prefix  [varchar] (5) NULL, " & _
                "GOV_PRV_Suffix  [varchar] (5) NULL, " & _
                "GOV_PRV_Credential  [varchar] (20) NULL) "
                '[BLI_Key] [bigint] IDENTITY(1,1) NOT NULL,
            x = ExecuteSQL(mainQry, rscol, rsmodal)
'20180605 - end
If GOVTIN.State = adStateOpen Then GOVTIN.Close
'from gov we will use:
'PRV_Last_name, PRV_First_Name, PRV_Middle_Name, PRV_Suffix, PRV_Credential
'20180809 - adding NPI to this for the office records

mainQry = "select isnull([82_Last_Org],space(0)),isnull([82_First],space(0)),isnull([NPI],space(0)),isnull(bli_key,space(0)),isnull([82_middle],space(0)),isnull([82_suffix],space(0)),isnull(prv_degree,space(0)),isnull([85_last_org],space(0)),isnull([NPI],space(0)) from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close

'left(replace(Gov_NPI.dbo.Government_NPI.prv_credential,'.', ''),10)
'mainQry = "select Gov_NPI.dbo.Government_NPI.NPI, Gov_NPI.dbo.Government_NPI.prv_last_name, Gov_NPI.dbo.Government_NPI.prv_first_name, Gov_NPI.dbo.Government_NPI.prv_middle_name, Gov_NPI.dbo.Government_NPI.prv_suffix, Gov_NPI.dbo.Government_NPI.prv_credential " & _

'mainQry = "select Gov_NPI.dbo.Government_NPI.NPI, Gov_NPI.dbo.Government_NPI.prv_last_name, Gov_NPI.dbo.Government_NPI.prv_first_name, Gov_NPI.dbo.Government_NPI.prv_middle_name, Gov_NPI.dbo.Government_NPI.prv_suffix, left(replace(Gov_NPI.dbo.Government_NPI.prv_credential,'.', ''),10), ltrim(rtrim(replace(replace(replace(replace(replace(replace(replace(replace(replace(Gov_NPI.dbo.Government_NPI.prv_offname,'''',''),'.',''),' LLC',''),' INC',''),' PLLC',''),' LLP',''),' PC',''),' LTD','') ,',',''))) " & _
          "from gov_npi.dbo.government_npi " & _
          "where " & _
          "  " & _
          "Gov_NPI.dbo.Government_NPI.[prv_offname] = '" & GOVTIN(7) & "' and " & _
          "gov_npi.dbo.government_npi.npi = '" & GOVTIN(2) & "' "
mainQry = "select Gov_NPI.dbo.Government_NPI.NPI, Gov_NPI.dbo.Government_NPI.prv_last_name, Gov_NPI.dbo.Government_NPI.prv_first_name, Gov_NPI.dbo.Government_NPI.prv_middle_name, Gov_NPI.dbo.Government_NPI.prv_suffix, left(replace(Gov_NPI.dbo.Government_NPI.prv_credential,'.', ''),10), ltrim(rtrim(replace(replace(replace(replace(replace(replace(replace(replace(replace(Gov_NPI.dbo.Government_NPI.bli_offname,'''',''),'.',''),' LLC',''),' INC',''),' PLLC',''),' LLP',''),' PC',''),' LTD','') ,',',''))) " & _
          "from gov_npi.dbo.government_npi " & _
          "where " & _
          "  " & _
          "Gov_NPI.dbo.Government_NPI.[bli_offname] = '" & GOVTIN(7) & "' and " & _
          "gov_npi.dbo.government_npi.npi = '" & GOVTIN(2) & "' "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic

'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'SQL = "Insert into " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_GOVNPI_Match (BLI_Key, [82_NPI], [85_last_org]) " & _
      "select '" & GOVTIN(3) & "', '" & GOVTIN(2) & "', '" & GOVTIN(7) & "'   "
      
'      x = ExecuteSQL2(SQL, spErr, sqlRow)
      
Else
'20181030 - now we only want the offices that come back blank.
'20180607 - we did not match on npi and name, so lets get results of just the npi
If temp_results_GOV_Values.State = adStateOpen Then temp_results_GOV_Values.Close

'left(replace(Gov_NPI.dbo.Government_NPI.prv_credential,'.', ''),10)
'mainQry = "select Gov_NPI.dbo.Government_NPI.NPI, Gov_NPI.dbo.Government_NPI.prv_last_name, Gov_NPI.dbo.Government_NPI.prv_first_name, Gov_NPI.dbo.Government_NPI.prv_middle_name, Gov_NPI.dbo.Government_NPI.prv_suffix, Gov_NPI.dbo.Government_NPI.prv_credential " & _

'20181018 - this was just 4 quotes
'mainQry = "select distinct Gov_NPI.dbo.Government_NPI.NPI, Gov_NPI.dbo.Government_NPI.prv_last_name, Gov_NPI.dbo.Government_NPI.prv_first_name, Gov_NPI.dbo.Government_NPI.prv_middle_name, Gov_NPI.dbo.Government_NPI.prv_suffix, left(replace(Gov_NPI.dbo.Government_NPI.prv_credential,'.', ''),10), ltrim(rtrim(replace(replace(replace(replace(replace(replace(replace(replace(replace(Gov_NPI.dbo.Government_NPI.prv_offname,'''',''),'.',''),' LLC',''),' INC',''),' PLLC',''),' LLC',''),' PC',''),' LTD','') ,',',''))) " & _
          "from gov_npi.dbo.government_npi " & _
          "where " & _
          "  " & _
          "ltrim(rtrim(Gov_NPI.dbo.Government_NPI.prv_offname)) = '' and  " & _
          "gov_npi.dbo.government_npi.npi = '" & GOVTIN(2) & "' "
mainQry = "select distinct Gov_NPI.dbo.Government_NPI.NPI, Gov_NPI.dbo.Government_NPI.prv_last_name, Gov_NPI.dbo.Government_NPI.prv_first_name, Gov_NPI.dbo.Government_NPI.prv_middle_name, Gov_NPI.dbo.Government_NPI.prv_suffix, left(replace(Gov_NPI.dbo.Government_NPI.prv_credential,'.', ''),10), ltrim(rtrim(replace(replace(replace(replace(replace(replace(replace(replace(replace(Gov_NPI.dbo.Government_NPI.bli_offname,'''',''),'.',''),' LLC',''),' INC',''),' PLLC',''),' LLC',''),' PC',''),' LTD','') ,',',''))) " & _
          "from gov_npi.dbo.government_npi " & _
          "where " & _
          "  " & _
          "ltrim(rtrim(Gov_NPI.dbo.Government_NPI.bli_offname)) = '' and  " & _
          "gov_npi.dbo.government_npi.npi = '" & GOVTIN(2) & "' "
          '20180810 - we added to get where the gov name <> blank
temp_results_GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic

string_small_degree = ""
If Not temp_results_GOV_Values.EOF Then
'If GOV_Values(1) Is Null Or GOV_Values(1) = "" Then
    If Replace(temp_results_GOV_Values(5), "'", "") Like "*,*" Then
        string_small_degree = Left(Replace(temp_results_GOV_Values(5), "'", ""), (InStr(Replace(temp_results_GOV_Values(5), "'", ""), ",")) - 1)
    Else
        string_small_degree = LTrim(RTrim(UCase(temp_results_GOV_Values(5))))
    End If
    
new_office_name = Replace(temp_results_GOV_Values(2), "'", "") + " " + Replace(temp_results_GOV_Values(3), "'", "") + " " + Replace(temp_results_GOV_Values(1), "'", "") + " " + Replace(temp_results_GOV_Values(4), "'", "") + " " + string_small_degree
new_office_name = Replace(new_office_name, "  ", " ")
new_office_name = LTrim(RTrim(GetName_forNames(new_office_name)))
'    SQL = "Insert into " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match ([85_last_Org],[BLI_Key],[82_NPI], PRV_Last_Name, PRV_First_Name, PRV_Middle_Name , PRV_SUffix ,PRV_Degree ,  GOV_PRV_Last_name, GOV_PRV_First_Name  , GOV_PRV_Middle_Name ,  GOV_PRV_Prefix ,  GOV_PRV_Suffix,  GOV_PRV_Credential, Always_Allow, GOV_PRVOFFICE) " & _
      "select '" & Replace(GOVTIN(7), "'", "") & "' , '" & GOVTIN(3) & "', '" & GOVTIN(2) & "' , '" & Replace(GOVTIN(0), "'", "") & "', '" & Replace(GOVTIN(1), "'", "") & "', '" & Replace(GOVTIN(4), "'", "") & "', '" & GOVTIN(5) & "', '" & GOVTIN(6) & "' , '" & Replace(temp_results_GOV_Values(1), "'", "") & "', '" & Replace(temp_results_GOV_Values(2), "'", "") & "', '" & Replace(temp_results_GOV_Values(3), "'", "") & "', '',  '" & temp_results_GOV_Values(4) & "', '" & temp_results_GOV_Values(5) & "', '', '" & temp_results_GOV_Values(6) & "'       "
'20200407 - added ", "'", "") " around the temp_results_GOV_Values(5) below.
    SQL = "Insert into " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match ([85_last_Org],[BLI_Key],[82_NPI], PRV_Last_Name, PRV_First_Name, PRV_Middle_Name , PRV_SUffix ,PRV_Degree ,  GOV_PRV_Last_name, GOV_PRV_First_Name  , GOV_PRV_Middle_Name ,  GOV_PRV_Prefix ,  GOV_PRV_Suffix,  GOV_PRV_Credential, Always_Allow, GOV_PRVOFFICE) " & _
      "select '" & Replace(GOVTIN(7), "'", "") & "' , '" & GOVTIN(3) & "', '" & GOVTIN(2) & "' , '" & Replace(GOVTIN(0), "'", "") & "', '" & Replace(GOVTIN(1), "'", "") & "', '" & Replace(GOVTIN(4), "'", "") & "', '" & GOVTIN(5) & "', '" & GOVTIN(6) & "' , '" & Replace(temp_results_GOV_Values(1), "'", "") & "', '" & Replace(temp_results_GOV_Values(2), "'", "") & "', '" & Replace(temp_results_GOV_Values(3), "'", "") & "', '',  '" & temp_results_GOV_Values(4) & "', '" & Replace(temp_results_GOV_Values(5), "'", "") & "', '', '" & new_office_name & "'       "

'      "select '" & GOVTIN(7) & "' , '" & GOVTIN(3) & "', '" & GOVTIN(2) & "' , '" & GOVTIN(0) & "', '" & GOVTIN(1) & "', '" & GOVTIN(4) & "', '" & GOVTIN(5) & "', '" & GOVTIN(6) & "' , '" & temp_results_GOV_Values(1) & "', '" & temp_results_GOV_Values(2) & "', '" & temp_results_GOV_Values(3) & "', '',  '" & temp_results_GOV_Values(4) & "', '" & temp_results_GOV_Values(5) & "', ''       "

'      "select '" & GOVTIN(7) & "' , '" & GOVTIN(3) & "', '" & GOVTIN(2) & "' , '" & GOVTIN(0) & "', '" & GOVTIN(1) & "', '" & GOVTIN(4) & "', , '" & GOVTIN(5) & "', , '" & GOVTIN(6) & "' , '', '', '', '', , '', ''       "
'      "select '" & GOVTIN(3) & "', '" & GOVTIN(2) & "' where ltrim(rtrim('" & GOVTIN(2) & "')) <> ''  "
      x = ExecuteSQL2(SQL, spErr, sqlRow)
Else
'20181015 - we do not have an office name for that npi, so we are going to skip it
''we need to replace any apostrophe with blanks in office and names Replace(strTemp, "'", "")
''20180810, these cases we are doing offices, so instead of  '" & GOVTIN(2) & "' we will use  '" & GOVTIN(8) & "'
'    SQL = "Insert into " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match ([85_last_Org],[BLI_Key],[82_NPI], PRV_Last_Name, PRV_First_Name, PRV_Middle_Name , PRV_SUffix ,PRV_Degree ,  GOV_PRV_Last_name, GOV_PRV_First_Name  , GOV_PRV_Middle_Name ,  GOV_PRV_Prefix ,  GOV_PRV_Suffix,  GOV_PRV_Credential, Always_Allow, GOV_PRVOFFICE) " & _
'      "select '" & Replace(GOVTIN(7), "'", "") & "' , '" & GOVTIN(3) & "', '" & GOVTIN(8) & "' , '" & Replace(GOVTIN(0), "'", "") & "', '" & Replace(GOVTIN(1), "'", "") & "', '" & Replace(GOVTIN(4), "'", "") & "', '" & GOVTIN(5) & "', '" & GOVTIN(6) & "' , '', '', '', '' , '', '', '" & temp_results_GOV_Values(6) & "'       "
'      '"select '" & GOVTIN(7) & "' , '" & GOVTIN(3) & "', '" & GOVTIN(2) & "' , '" & GOVTIN(0) & "', '" & GOVTIN(1) & "', '" & GOVTIN(4) & "', '" & GOVTIN(5) & "', '" & GOVTIN(6) & "' , '', '', '', '' , '', '', ''       "
'
''      "select '" & GOVTIN(7) & "' , '" & GOVTIN(3) & "', '" & GOVTIN(2) & "' , '" & GOVTIN(0) & "', '" & GOVTIN(1) & "', '" & GOVTIN(4) & "', , '" & GOVTIN(5) & "', , '" & GOVTIN(6) & "' , '" & GOV_Values(1) & "', '" & GOV_Values(2) & "', '" & GOV_Values(3) & "', '', , '" & GOV_Values(4) & "', '" & GOV_Values(5) & "'       "
''      "select '" & GOVTIN(3) & "', '" & GOVTIN(2) & "' where ltrim(rtrim('" & GOVTIN(2) & "')) <> ''  "
'      x = ExecuteSQL2(SQL, spErr, sqlRow)
End If
End If

'GOVTIN.MoveNext
'Wend


'20180809 - Gerard asked we do offices to GOVNPI also
'we need to move the govtin.movenext and the wend to below this
'Gov_NPI.dbo.Government_NPI.prv_offname = '" & GOVTIN(7) & "' and
If GOV_Values_Office.State = adStateOpen Then GOV_Values_Office.Close

'20181015 - i dont think we care
''20180928 - added the 4 apostrophes to get rid of single apostrophe when reading in
'mainQry = "select Gov_NPI.dbo.Government_NPI.NPI, replace(Gov_NPI.dbo.Government_NPI.prv_offname,'''','') " & _
'          "from gov_npi.dbo.government_npi " & _
'          "where " & _
'          " " & _
'          "ltrim(rtrim(Gov_NPI.dbo.Government_NPI.[prv_offname])) = '' and " & _
'          "gov_npi.dbo.government_npi.npi = '" & GOVTIN(8) & "' "
'GOV_Values_Office.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'
'If Not GOV_Values_Office.EOF Then
''GOV_Values_Office(1) = Replace(GOV_Values_Office(1), "'", "")
'SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match  " & _
'      " " & _
'      "where [82_NPI] = '" & GOVTIN(8) & "' and " & _
'      " [85_last_org] = '" & GOV_Values_Office(1) & "' "
'x = ExecuteSQL2(SQL, spErr, sqlRow)
'End If
'20180809 - end
'20181015 - end

GOVTIN.MoveNext
Wend

'20180626 - we will need to delete from our table, where we have always allow marked with a "Y" in the table_full_name_xref
'Stop
'we wont have any yet. just 1 in testing
'this does where we've previously made a name x-ref
SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match " & _
      "from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match join " & _
      "surehit.dbo.Office_Xref b on " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.[82_NPI] = b.[NPI] " & _
      "and  " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.[85_last_org] = b.Office_in " & _
      "  " & _
      "  " & _
      "  " & _
      "where b.always_allow = 'Y' "
x = ExecuteSQL2(SQL, spErr, sqlRow)
'Stop
'20180626 - end removal of always allowed

'20180919 - lets delete where the name and NPI match

'20180919 - end

'20180712 - lets delete our dups
SQL = "delete From " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match " & _
      "WHERE (BLI_Key not IN ( " & _
      "SELECT MIN(BLI_Key) AS bli_key " & _
      "FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match AS Temp_Table_Inbound_No_GOVNPI_Match_1 " & _
      "GROUP BY [85_Last_Org] )) "
x = ExecuteSQL2(SQL, spErr, sqlRow)
'20180712 - done deleting dups

'20180812 - lets delete our Offices with a "Y"
SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match join " & _
      "surehit.dbo.Office_Xref b on " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.[82_NPI] = b.[NPI] " & _
      "and " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.[85_last_org] = b.Office_In " & _
      "where b.always_allow = 'Y' "
x = ExecuteSQL2(SQL, spErr, sqlRow)
'Stop

'20181018 - lets delete our recs where our office equals the adjusted offices
SQL = "delete from " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match " & _
      "WHERE (" & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.[85_Last_Org] = " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match.GOV_PRVOFFICE) "
x = ExecuteSQL2(SQL, spErr, sqlRow)
'20181018 - end
If flgShowAgain = "N" Or flgProcessAgain = "N" Then
'Exit Sub
End If
'20180812 - done deleting our Offices with a "Y"

''20180810 - if we dont have any recs then dont show the table:
'    mainQry = "Select count(bli_key) from  " & STRCLIENT_CODE & ".dbo.Temp_Table_Inbound_No_GOVNPI_Match "
'    x = ExecuteSQL(mainQry, rscol, rsmodal)
'    If Trim(rscol(0, 0)) = 0 Then
'    Exit Sub
'    'Call cmdCloseView_Click
'        Unload frmKeywords
'        viewTable = ""
'        GoTo WeHaveNothingToShow
'    End If
''20180810 - end

End Function

Function check_for_full_name_xrefs()
'SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET " & _
"[82_last_org] = Surehit.dbo.Table_Full_Name_Xref.outbound_last_name , " & _
"[82_first] = Surehit.dbo.Table_Full_Name_Xref.outbound_first_name , " & _
"[82_middle] = Surehit.dbo.Table_Full_Name_Xref.outbound_middle_init, " & _
"[82_suffix] = Surehit.dbo.Table_Full_Name_Xref.outbound_suffix , " & _
"[prv_degree] = Surehit.dbo.Table_Full_Name_Xref.outbound_degree " & _
"from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers join Table_Full_Name_Xref on " & _
"[82_last_org] = Surehit.dbo.Table_Full_Name_Xref.inbound_last_name and " & _
"[82_first] = Surehit.dbo.Table_Full_Name_Xref.inbound_first_name and " & _
"[82_middle] = Surehit.dbo.Table_Full_Name_Xref.inbound_middle_init and " & _
"[82_suffix] = Surehit.dbo.Table_Full_Name_Xref.inbound_suffix and " & _
"[prv_degree] = Surehit.dbo.Table_Full_Name_Xref.inbound_degree "

'20180624 - changed to include NPI/first/last as matching criteria
'20181203 - adding where Always_Allow <> 'Y'
SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET " & _
"[82_last_org] = Surehit.dbo.Table_Full_Name_Xref.outbound_last_name , " & _
"[82_first] = Surehit.dbo.Table_Full_Name_Xref.outbound_first_name , " & _
"[82_middle] = Surehit.dbo.Table_Full_Name_Xref.outbound_middle_init, " & _
"[82_suffix] = Surehit.dbo.Table_Full_Name_Xref.outbound_suffix , " & _
"[prv_degree] = Surehit.dbo.Table_Full_Name_Xref.outbound_degree " & _
"from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers join Table_Full_Name_Xref on " & _
"[82_last_org] = Surehit.dbo.Table_Full_Name_Xref.inbound_last_name and " & _
"[82_first] = Surehit.dbo.Table_Full_Name_Xref.inbound_first_name and " & _
" " & _
" " & _
" " & _
"Inbound_EDI_Providers.[82_NPI] = Surehit.dbo.Table_Full_Name_Xref.[82_NPI] " & _
"where Surehit.dbo.Table_Full_Name_Xref.Always_Allow <> 'Y' "

 x = ExecuteSQL2(SQL, spErr, sqlRow)
 'Stop
 '20180919 - include NPI when 85*1
' SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET " & _
"[82_last_org] = Surehit.dbo.Table_Full_Name_Xref.outbound_last_name , " & _
"[82_first] = Surehit.dbo.Table_Full_Name_Xref.outbound_first_name , " & _
"[82_middle] = Surehit.dbo.Table_Full_Name_Xref.outbound_middle_init, " & _
"[82_suffix] = Surehit.dbo.Table_Full_Name_Xref.outbound_suffix , " & _
"[prv_degree] = Surehit.dbo.Table_Full_Name_Xref.outbound_degree " & _
"from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers join Table_Full_Name_Xref on " & _
"[82_last_org] = Surehit.dbo.Table_Full_Name_Xref.inbound_last_name and " & _
"[82_first] = Surehit.dbo.Table_Full_Name_Xref.inbound_first_name and " & _
" " & _
" " & _
" " & _
"Inbound_EDI_Providers.[NPI] = Surehit.dbo.Table_Full_Name_Xref.[82_NPI] and " & _
"Inbound_EDI_Providers.[85_Type] = '1' and  " & _
"Inbound_EDI_Providers.[82_NPI] = '' "

 'x = ExecuteSQL2(SQL, spErr, sqlRow)
End Function
Function keywords()
Dim SQL As String
Dim rscol, rsmodal, rscol1, rsmodal1, x
Dim strFacName, strFacAttach, strFacType As String
Dim str, nRows, BLI_Key()
Dim i, k, lngloop As Integer
Dim sTokens() As String

'Step 2: Dealing with 82_First and 82_Last_org
   ' Updates Inbound_EDI_Providers for 82_Last_Org from Table_Last_Name,
   ' 82_ First   from Table_First_Name, 82 name columns (initialize) where 82_First or 82_Last_org = spaces.
'20170628 - we should have had this commented out and been calling the updated one.
'x = ExecuteSP("Keyword2_client" & "'" & strDB & "'", spErr)
x = ExecuteSP("Keyword2_Client_new" & "'" & strDB & "'", spErr)

'Step 1: Replacing abbreviations from Facility Name with Appropriate words
SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET [82_Type]='O' " & _
    "WHERE ([82_Type]<>'O' OR [82_Type] is null) AND [82_First] IS NOT NULL AND [82_First]<>'' AND [82_First]<>' '"
 x = ExecuteSQL2(SQL, spErr, sqlRow)

SQL = "SELECT [85_Last_org], BLI_Key, [82_Type] From " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ORDER BY BLI_Key "
 x = ExecuteSQL(SQL, rscol, rsmodal)
 If x = "0" Then
   nRows = UBound(rscol, 2)
   For i = 0 To nRows
      sTokens = Split(Trim(rscol(0, i)))
      strFacType = Trim(rscol(2, i))
      For lngloop = LBound(sTokens) To UBound(sTokens)
                 SQL = "Select OutBound_Facility_Keyword, Outbound_Facility_Type from Table_Facility_Keyword a where a.Inbound_Facility_Keyword = " & "'" & Trim(UCase(sTokens(lngloop))) & "'"
                  k = ExecuteSQL(SQL, rscol1, rsmodal1)
                If k = 0 Then
                    strFacAttach = Trim(rscol1(0, 0))
                    strFacName = strFacName & " " & strFacAttach
                    If Len(Trim(rscol1(1, 0))) > 0 Then
                        strFacType = Trim(rscol1(1, 0))
                    End If
                Else
                    strFacName = strFacName & " " & UCase(sTokens(lngloop))
                End If
      Next
            SQL = "Update a Set a.[85_Last_Org] = left(" & "'" & Trim(strFacName) & "',50), a.[82_Type] = " & "'" & Trim(strFacType) & " ' from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a Where a.Bli_Key= " & "'" & Trim(rscol(1, i)) & "'"
            k = ExecuteSQL2(SQL, spErr, sqlRow)
            strFacName = ""
            strFacType = ""
      Next i
End If

'20130717
SQL = "SELECT [FA_Last_org], BLI_Key, [82_Type] From " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ORDER BY BLI_Key "
 x = ExecuteSQL(SQL, rscol, rsmodal)
 If x = "0" Then
   nRows = UBound(rscol, 2)
   For i = 0 To nRows
      sTokens = Split(Trim(rscol(0, i)))
      strFacType = Trim(rscol(2, i))
      For lngloop = LBound(sTokens) To UBound(sTokens)
                 SQL = "Select OutBound_Facility_Keyword, Outbound_Facility_Type from Table_Facility_Keyword a where a.Inbound_Facility_Keyword = " & "'" & Trim(UCase(sTokens(lngloop))) & "'"
                  k = ExecuteSQL(SQL, rscol1, rsmodal1)
                If k = 0 Then
                    strFacAttach = Trim(rscol1(0, 0))
                    strFacName = strFacName & " " & strFacAttach
                    If Len(Trim(rscol1(1, 0))) > 0 Then
                        strFacType = Trim(rscol1(1, 0))
                    End If
                Else
                    strFacName = strFacName & " " & UCase(sTokens(lngloop))
                End If
      Next  'commented out for FA:  a.[82_Type] = " & "'" & Trim(strFacType) & " '
            SQL = "Update a Set a.[FA_Last_Org] = left(" & "'" & Trim(strFacName) & "',50) from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a Where a.Bli_Key= " & "'" & Trim(rscol(1, i)) & "'"
            k = ExecuteSQL2(SQL, spErr, sqlRow)
            strFacName = ""
            strFacType = ""
      Next i
End If

'20130717 - end

SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET [82_Type]='H' " & _
    "where ([85_Last_Org] LIKE '%Surgery Center%' " & _
    "OR [85_Last_Org] LIKE '%Skilled Nursing%' " & _
    "OR [85_Last_Org] LIKE '%Medical Center%') AND ([82_last_org] IS NULL OR [82_last_org]='' OR [82_last_org]=' ')"
 x = ExecuteSQL2(SQL, spErr, sqlRow)
SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET [82_Type]='C' " & _
    "where [82_Type] NOT IN('H','R','L','E') " & _
    "AND ([82_first] IS NULL OR [82_first]='' OR [82_first]=' ')"
 x = ExecuteSQL2(SQL, spErr, sqlRow)


    Screen.MousePointer = vbDefault

End Function
Function keywords_last()
Dim SQL As String
Dim rscol, rsmodal, rscol1, rsmodal1, x
Dim strFacName, strFacAttach, strFacType As String
Dim str, nRows, BLI_Key()
Dim i, k, lngloop As Integer
Dim sTokens() As String

'20181205 - we will set it back to blank from the 111 and set the 82_npi back to blank too
    
    If UCase(flgClient_Export_Format) = "VBA" Then
    mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET [82_NPI]= '' , " & _
        "[82_entity_id_code] = ''  " & _
        "  " & _
        "  " & _
        "  " & _
        "WHERE " & _
        " " & _
        "[82_entity_id_code] = '111' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    End If
'20181205 - end

'Step 2: Dealing with 82_First and 82_Last_org
   ' Updates Inbound_EDI_Providers for 82_Last_Org from Table_Last_Name,
   ' 82_ First   from Table_First_Name, 82 name columns (initialize) where 82_First or 82_Last_org = spaces.
'20170628 - we should have had this commented out and been calling the updated one.
'x = ExecuteSP("Keyword2_client" & "'" & strDB & "'", spErr)
'20181029 - dont need
'x = ExecuteSP("Keyword2_Client_new" & "'" & strDB & "'", spErr)

'Step 1: Replacing abbreviations from Facility Name with Appropriate words
SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET [82_Type]='O' " & _
    "WHERE ([82_Type]<>'O' OR [82_Type] is null) AND [82_First] IS NOT NULL AND [82_First]<>'' AND [82_First]<>' '"
 x = ExecuteSQL2(SQL, spErr, sqlRow)

SQL = "SELECT [85_Last_org], BLI_Key, [82_Type] From " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ORDER BY BLI_Key "
 x = ExecuteSQL(SQL, rscol, rsmodal)
 If x = "0" Then
   nRows = UBound(rscol, 2)
   For i = 0 To nRows
      sTokens = Split(Trim(rscol(0, i)))
      strFacType = Trim(rscol(2, i))
      For lngloop = LBound(sTokens) To UBound(sTokens)
                 SQL = "Select OutBound_Facility_Keyword, Outbound_Facility_Type from Table_Facility_Keyword a where a.Inbound_Facility_Keyword = " & "'" & Trim(UCase(sTokens(lngloop))) & "'"
                  k = ExecuteSQL(SQL, rscol1, rsmodal1)
                If k = 0 Then
                    strFacAttach = Trim(rscol1(0, 0))
                    strFacName = strFacName & " " & strFacAttach
                    If Len(Trim(rscol1(1, 0))) > 0 Then
                        strFacType = Trim(rscol1(1, 0))
                    End If
                Else
                    strFacName = strFacName & " " & UCase(sTokens(lngloop))
                End If
      Next
            'SQL = "Update a Set a.[85_Last_Org] = left(" & "'" & Trim(strFacName) & "',50), a.[82_Type] = " & "'" & Trim(strFacType) & " ' from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a Where a.Bli_Key= " & "'" & Trim(rscol(1, i)) & "'"
            SQL = "Update a Set a.[82_Type] = " & "'" & Trim(strFacType) & " ' from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a Where a.Bli_Key= " & "'" & Trim(rscol(1, i)) & "'"
            k = ExecuteSQL2(SQL, spErr, sqlRow)
            strFacName = ""
            strFacType = ""
      Next i
End If

'20130717

'20130717 - end

SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET [82_Type]='H' " & _
    "where ([85_Last_Org] LIKE '%Surgery Center%' " & _
    "OR [85_Last_Org] LIKE '%Skilled Nursing%' " & _
    "OR [85_Last_Org] LIKE '%Medical Center%') AND ([82_last_org] IS NULL OR [82_last_org]='' OR [82_last_org]=' ')"
 x = ExecuteSQL2(SQL, spErr, sqlRow)
SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET [82_Type]='C' " & _
    "where [82_Type] NOT IN('H','R','L','E') " & _
    "AND ([82_first] IS NULL OR [82_first]='' OR [82_first]=' ')"
 x = ExecuteSQL2(SQL, spErr, sqlRow)


    Screen.MousePointer = vbDefault

End Function

Function Tin_Switch()
If flgTinSwitch = "y" Or flgTinSwitch = "Y" Then
    shConn.Execute "Update a Set a.PPO_Code = b.PPO_out from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers  a, Client_TIN_Switch b where a.Client_code=b.Client_code and a.[85_SSN_TIN]=b.TIN_in AND b.PPO_out is not null AND b.PPO_out <> '''' AND b.PPO_out<>'' '' "
End If

'20121231 - djs - Gerard says to get the first 9 and make it the TIN.  Then wehn we compare
'to see if key matches, we are doing the right 4 of the left 9 it reads from the claim.
'20110311 - djs - JHU sends 10 digit tins, we want to drop last number where a 0, 1, or 2.
If STRCLIENT_CODE = "NCAS142" Then
    shConn.Execute "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET [85_ssn_tin]= left([85_ssn_tin],9) "
End If

End Function

Function flgSkipNames_Logic()

If flgSkipNames = "Y" Then
'20171003 - added :  and len(ltrim(rtrim([82_first])))>0
    mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET [85_last_org]= " & _
        "[82_first] + case len([82_middle]) when 0 then space(0) else space(1) + [82_middle] end + " & _
        "case len([82_last_org]) when 0 then space(0) else space(1) + [82_last_org] end + " & _
        "case len([82_suffix]) when 0 then space(0) else space(1) + [82_suffix] end + " & _
        "case len([prv_degree]) when 0 then space(0) else space(1) + [prv_degree] end " & _
        "WHERE [85_Type]=1 and len(ltrim(rtrim([82_first])))>0"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'    If Len(spErr) > 0 Then GoTo SP_SQL_Error

'20171003 - changed updating these to null to changing them to blanks.

    mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET [82_last_org]=''," & _
        "[82_first]='',[82_middle]='', [82_prefix]='', [82_suffix]=''," & _
        "[PRV_degree]='' WHERE [85_Type]=1"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20171003 - added this to also include 85_type = 2
mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET [85_first]='',[85_middle]='', [85_prefix]='', [85_suffix]='' WHERE [85_Type]=1 or [85_Type]=2"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)



'    If Len(spErr) > 0 Then GoTo SP_SQL_Error
End If

End Function
Function ACS_DUP_Billing()
'20191211
If UCase(STRCLIENT_CODE) = "ACS158" And ((Left(Right(GS_8, 5), 3) = "224" Or Left(Right(GS_8, 5), 3) = "097") Or (Left(Right(GS_8, 5), 3) = "222" Or Left(Right(GS_8, 5), 3) = "098")) Then
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
"INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
"[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
"ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
"contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], REF_D9) " & _
"select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
"a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
"a.BLI_ID, '', a.[82_Entity_ID_Code], 'ACSDUP', '', '', '', '', '', '', a.Spec_Code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, a.Effective_Date, " & _
"a.Termination_Date, a.PPO_Code, a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
"a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
"a.Client_code, a.In_file, a.Net_Pay, a.discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
"a.[85_NPI], a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
"a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.REF_D9 " & _
"FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
"WHERE len([82_Last_org]) > 0 or [82_Last_org] is null "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'update networks to blank where we have ACSDUP as the 82_type
mainQry = "Update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
          "set PPO_Code = '' where [82_type] = 'ACSDUP' "
x = ExecuteSQL2(mainQry, spErr, sqlRow)


End If
'20191211
End Function
Function Dup_Office_Name_Logic()
'20130613 - from KYH
'**************************************************************************
'20110317 - djs - adding in our dup records of only the office name here:
'20110317 - djs - we are inserting duplicate recs, only with office names for each of the imported recs
'DJS - 20100217 - where the flag is set, we will compare the files
'against the PPO_Routing.dbo.PPO_by_Tin table and insert the new PAR
'records.  If we match any, we will delete the nonPAR version of them.
If flgCreate_Dup_Office_Rec = "Y" Or flgCreate_Dup_Office_Rec = "y" Then


'20130723 - commenting out:
''djs - 20110401 - setting 85_last_org to value of FA_Last_Org so key is created correctly.
'20191220 - not if ACS, we dont use the FA office
If UCase(STRCLIENT_CODE) = "ACS158" Then
'do nothing, we dont want to put blank in there, we are not using the FA office for ACS
Else
mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET [85_last_org]= FA_Last_Org, FA_Last_Org = [85_last_org] " & _
        "where (([82_entity_id_code] is null) or ([82_entity_id_code] in ('', ' '))) and (([82_Last_Org] is null) or ([82_Last_Org] in ('', ' ')))"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
''end - djs - 20110401
'20130723 - end comment

End If
'20191220 - end our if

'20130723 - added:
''djs - 20110401 - setting 85_last_org to value of FA_Last_Org so key is created correctly.
'mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET [85_last_org]= FA_Last_Org " & _
'        "where (([85_last_org] is null) or ([85_last_org] in ('', ' ')))"
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET FA_Last_Org = [85_last_org] " & _
'        "where (([fa_last_org] is null) or ([fa_last_org] in ('', ' ')))"
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
''end - djs - 20110401
'20130723 - end comment


'20110323 - if our flgTinNoMasterRec = Y then we don't want to create the master facility provider rec
If flgTinNoMasterRec = "Y" Or flgTinNoMasterRec = "y" Then





'20190830 - if UNITEDAG we are doing it with the 85 NPI on the dup recs - probably the way it should be all around
If UCase(STRCLIENT_CODE) = "UNITEDAG" Then

'20130724 - need to switch the NPI and 82 NPI if we are making a duplicate
'djs added the set identity as the first line.
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
"INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
"[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
"ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
"contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], REF_D9) " & _
"select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
"a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
"a.BLI_ID, '', a.[82_Entity_ID_Code], 'DUP', '', '', '', '', '', '', a.Spec_Code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, a.Effective_Date, " & _
"a.Termination_Date, a.PPO_Code, a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
"a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
"a.Client_code, a.In_file, a.Net_Pay, a.discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
"a.[85_NPI], a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
"a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.REF_D9 " & _
"FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a WHERE ([85_Last_org] NOT LIKE '% ' + [82_Last_org] + '%') AND ([85_Last_org] NOT LIKE '%' + [82_Last_org] + ' %') AND ([85_Last_org] <> [82_Last_org]) AND ([85_SSN_TIN] NOT IN (SELECT [85_ssn_tin] FROM " & STRCLIENT_CODE & ".dbo.edi_providers)) AND ([82_First] IS NOT NULL) AND ([82_First] NOT IN ('', ' '))"
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20190911 - changed this to [85_ssn_tin] to edi_providers from TIN from TIN_List_No_Master_Rec
'20110331 - the above was this below, but we want to use the FA info to create the keys.
'Stop
'20241017 - removing this for now
ElseIf UCase(STRCLIENT_CODE) = "xVAULT" Then
'FA_Last_org instead of 85_last_org
'for vault, we do not to check to see if we've sent the TIN previously, we do it for every record
'mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
"INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
"[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
"ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
"contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
"select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
"a.[85_Entity_ID_Code], a.[85_Type], a.[FA_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[FA_Addr1], a.[FA_Addr2], a.[FA_City], a.[FA_State], a.[FA_Zip], a.[FA_Country], " & _
"a.BLI_ID, '', a.[82_Entity_ID_Code], 'DUP', '', '', '', '', '', '', a.Spec_Code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, a.Effective_Date, " & _
"a.Termination_Date, a.PPO_Code, a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA,  " & _
"a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, '', a.ZP4_Errors_FA, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
"a.Client_code, a.In_file, a.Net_Pay, a.discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.FA_Last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
"a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
"a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.REF_D9 " & _
"FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
"WHERE ([85_Last_org] NOT LIKE '% ' + [82_Last_org] + '%') AND ([85_Last_org] NOT LIKE '%' + [82_Last_org] + ' %') AND ([85_Last_org] <> [82_Last_org]) " & _
"AND ([82_First] IS NOT NULL) AND ([82_First] NOT IN ('', ' '))"
'20241016 - removed:  "AND ([85_SSN_TIN] NOT IN (SELECT TIN FROM " & STRCLIENT_CODE & ".dbo.TIN_List_No_Master_Rec)) "

'20241016 - make it normal again for a moment
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
"INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
"[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
"ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
"contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
"select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
"a.[85_Entity_ID_Code], a.[85_Type], a.[FA_Last_org], '', '', '', '', a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[FA_Addr1], a.[FA_Addr2], a.[FA_City], a.[FA_State], a.[FA_Zip], a.[FA_Country], " & _
"a.BLI_ID, '', a.[82_Entity_ID_Code], 'DUP', '', '', '', '', '', '', a.Spec_Code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, a.Effective_Date, " & _
"a.Termination_Date, a.PPO_Code, a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], a.Pos, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA,  " & _
"a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, '', a.ZP4_Errors_FA, a.BLI_Key, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County, a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Errors,  " & _
"a.Client_code, a.In_file, a.Net_Pay, a.discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
"a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
"a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.REF_D9 " & _
"FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a WHERE ([85_Last_org] NOT LIKE '% ' + [82_Last_org] + '%') AND ([85_Last_org] NOT LIKE '%' + [82_Last_org] + ' %') AND ([85_Last_org] <> [82_Last_org]) AND ([82_First] IS NOT NULL) AND ([82_First] NOT IN ('', ' '))"
'20241016 - removed from where clause:  AND ([85_SSN_TIN] NOT IN (SELECT TIN FROM " & STRCLIENT_CODE & ".dbo.TIN_List_No_Master_Rec))
x = ExecuteSQL2(mainQry, spErr, sqlRow)

Else

'20130724 - need to switch the NPI and 82 NPI if we are making a duplicate
'djs added the set identity as the first line.
'20241016 - need special entry for Vault
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
"INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
"[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
"ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
"contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
"select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
"a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
"a.BLI_ID, '', a.[82_Entity_ID_Code], 'DUP', '', '', '', '', '', '', a.Spec_Code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, a.Effective_Date, " & _
"a.Termination_Date, a.PPO_Code, a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
"a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
"a.Client_code, a.In_file, a.Net_Pay, a.discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
"a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
"a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.REF_D9 " & _
"FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a WHERE ([85_Last_org] NOT LIKE '% ' + [82_Last_org] + '%') AND ([85_Last_org] NOT LIKE '%' + [82_Last_org] + ' %') AND ([85_Last_org] <> [82_Last_org]) AND ([85_SSN_TIN] NOT IN (SELECT TIN FROM " & STRCLIENT_CODE & ".dbo.TIN_List_No_Master_Rec)) AND ([82_First] IS NOT NULL) AND ([82_First] NOT IN ('', ' '))"
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20110331 - the above was this below, but we want to use the FA info to create the keys.
End If
Else 'keep it as it was - do indeed create the master facility provider record
'djs added the set identity as the first line.



'20190830 - if UNITEDAG we are doing it with the 85 NPI on the dup recs - probably the way it should be all around
If UCase(STRCLIENT_CODE) = "UNITEDAG" Then  'keep it as it was - do indeed create the master facility provider record

'djs added the set identity as the first line.
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
"INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
"[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
"ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
"contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], REF_D9) " & _
"select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
"a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
"a.BLI_ID, '', a.[82_Entity_ID_Code], 'DUP', '', '', '', '', '', '', a.Spec_Code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, a.Effective_Date, " & _
"a.Termination_Date, a.PPO_Code, a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
"a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
"a.Client_code, a.In_file, a.Net_Pay, a.discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
"a.[85_NPI], a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
"a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.REF_D9 " & _
"FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a WHERE ([85_Last_org] NOT LIKE '% ' + [82_Last_org] + '%') AND ([85_Last_org] NOT LIKE '%' + [82_Last_org] + ' %') AND ([85_Last_org] <> [82_Last_org]) AND ([85_SSN_TIN] NOT IN (SELECT [85_ssn_tin] FROM " & STRCLIENT_CODE & ".dbo.edi_providers)) AND ([82_First] IS NOT NULL) AND ([82_First] NOT IN ('', ' '))"
'20190911 - changed this to [85_ssn_tin] to edi_providers from TIN from TIN_List_No_Master_Rec
'"From Inbound_EDI_Providers where Inbound_EDI_Providers.[82_First] is not null and Inbound_EDI_Providers.[82_First] not in ('', ' ')"
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'Stop
'Else

'20191216 - acs
'we are not going to copy the spec code to the duplicated office records since this will be re-calculated off the NPI
'a.Spec_Code, a.Medicare_Number  --> this is where i changed a.Spec_Code to double ticky.
'20191219 - we are only going to do the duplicate if the first name is not null or blank.
ElseIf UCase(STRCLIENT_CODE) = "ACS158" Then
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
"INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
"[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
"ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
"contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
"select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
"a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
"a.BLI_ID, '', a.[82_Entity_ID_Code], 'DUP', '', '', '', '', '', '', '', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, a.Effective_Date, " & _
"a.Termination_Date, a.PPO_Code, a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
"a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
"a.Client_code, a.In_file, a.Net_Pay, a.discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
"a.[85_NPI], a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
"a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.REF_D9 " & _
"FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a WHERE ([82_First] IS NOT NULL) AND ([82_First] NOT IN ('', ' '))"
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20191219 - we are calling this because we dont have the taxonomy, but we will derive it from the NPI.  We should now not be getting UK/UK when we have legit match
Call Populate_Specs_on_import

Else
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
"INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
"[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
"ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
"contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
"select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
"a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
"a.BLI_ID, '', a.[82_Entity_ID_Code], 'DUP', '', '', '', '', '', '', a.Spec_Code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, a.Effective_Date, " & _
"a.Termination_Date, a.PPO_Code, a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
"a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
"a.Client_code, a.In_file, a.Net_Pay, a.discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
"a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
"a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.REF_D9 " & _
"FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a WHERE ([85_Last_org] NOT LIKE '% ' + [82_Last_org] + '%') AND ([85_Last_org] NOT LIKE '%' + [82_Last_org] + ' %') AND ([85_Last_org] <> [82_Last_org]) AND ([85_SSN_TIN] NOT IN (SELECT TIN FROM " & STRCLIENT_CODE & ".dbo.TIN_List_No_Master_Rec)) AND ([82_First] IS NOT NULL) AND ([82_First] NOT IN ('', ' '))"

'"From Inbound_EDI_Providers where Inbound_EDI_Providers.[82_First] is not null and Inbound_EDI_Providers.[82_First] not in ('', ' ')"
x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If '20190830

End If
'djs turned identity insert off again.
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF"
x = ExecuteSQL2(mainQry, spErr, sqlRow)



'20130723 - commenting out:
'DJS - 20110331 - need to use the other address to create our key for DUP recs.
'20241016 - may have addressed this above for vault
'20241017 - removing for now
If UCase(STRCLIENT_CODE) <> "xVAULT" Then
mainQry = "Update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set ZP4_Addr1_FA = ZP4_Addr1, FA_Last_Org = [85_last_org], " & _
"ZP4_City_FA = ZP4_City, ZP4_State_FA = ZP4_State, ZP4_Zip_FA = ZP4_Zip, ZP4_Zip4_FA = ZP4_Zip4, " & _
"ZP4_County_FA = ZP4_County where [82_type] = 'DUP'"
'mainQry = "Update Inbound_EDI_Providers set ZP4_Addr1_FA = ZP4_Addr1, FA_Last_Org = [85_last_org],
x = ExecuteSQL2(mainQry, spErr, sqlRow)
End If
'end 20241016
'end - 20110331
'20130723 - end commenting

'mainQry = "delete from Inbound_EDI_Providers from Inbound_EDI_Providers join PPO_Routing.dbo.Pre_Adj_router on Inbound_EDI_Providers.[85_SSN_TIN] = PPO_Routing.dbo.Pre_Adj_router.Taxid and (Inbound_EDI_Providers.PPO_Code = 'NonPar' or Inbound_EDI_Providers.PPO_Code = '')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
End If
'end DJS - 20100217
'20110317 - end djs
'20110317 - end djs - office dup records

'20190830 - we want to wipe out the rendering npi if we dont have a name
'20131120 - new, we want to blank the 82_NPI where we don't have a name
'20141017 - but not if ACS...
'If UCase(STRCLIENT_CODE) = "ACS158" Then
'nothing
'Else
'20190917 - we know we want to do this for UnitedAg, but why wouldnt this be working for everyone else?
If UCase(STRCLIENT_CODE) = "UNITEDAG" Then
        SQL = "Update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set [82_NPI] = '' " & _
        "where [82_first] = '' or [82_first] = ' ' or [82_first] is null "
        x = ExecuteSQL2(SQL, spErr, sqlRow)
End If '20141017
'20131120 - end
'20190830 - end

'20130613 - end
End Function
Function Dup_Logic()
'20130613 - From KYH prog

'20110401 - setting the office as FA=85 for Dups
'20191220 - not if ACS158, so sure we need this for anything, would definately not want to swap names where the FA is blank, will have to see who this is for.
'20241016 - added vault to this statment
If UCase(STRCLIENT_CODE) = "ACS158" Or UCase(STRCLIENT_CODE) = "xVAULT" Then
'then we are not going to do this...
Else
mainQry = "Update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set FA_LAST_ORG = [85_Last_Org]  " & _
"where [82_type] = 'DUP'"
'mainQry = "Update Inbound_EDI_Providers set ZP4_Addr1_FA = ZP4_Addr1, FA_Last_Org = [85_last_org],
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'end - 20110401
End If
'20191220 - ending our if ACS158 check statement

'20130613 - end

'20210708 - we need to set our 82_type = 'DUP' when our 82_last_org is not blank.
'20210806 - adding first name to this as well
'20210908 - adding client specific Indecs
'20241017 - adding VAULT to the client selection
If UCase(STRCLIENT_CODE) = "INDECS" Or UCase(STRCLIENT_CODE) = "VAULT" Then
    mainQry = "Update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set [82_type] = 'DUP' " & _
    "where ltrim(rtrim([82_last_org])) <> '' and ltrim(rtrim([82_first])) <> ''"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
End If
'Stop
'20210708 - end
'20241031 - start - we need to check to see what our other DUP setting can be.
If UCase(STRCLIENT_CODE) = "VAULT" Then
    mainQry = "Update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set [82_type] = 'DUP', [82_Entity_ID_Code] = '82' " & _
    "where [82_Entity_ID_Code] = '55' " & _
    "and pos not in (select pos from [Vault].[dbo].[Inbound_EDI_Providers] where [82_type] = 'DUP')"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    mainQry = "Update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set [82_type] = 'DUP', [82_Entity_ID_Code] = '82' " & _
    "where [85_Entity_ID_Code] = '82' " & _
    "and pos not in (select pos from [Vault].[dbo].[Inbound_EDI_Providers] where [82_type] = 'DUP')"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    
    
End If
'20241031 - end

End Function
Function Iroute_logic_inbound_into_reprocess()

If flgIRoute = "Y" Then
    mainQry = "select * into ##reprocess from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    'If Len(spErr) > 0 Then GoTo SP_SQL_Error

    mainQry = "UPDATE ##reprocess SET Original_PPO = PPO_Code"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    'If Len(spErr) > 0 Then GoTo SP_SQL_Error

End If

End Function

Function Inbound_PPO_Update_Original_PPO_to_PPO()
'20120615 - what about errors with this instead of
'using ExecuteSQL2?
shConn.Execute "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET Original_PPO = PPO_Code"

End Function

Function Unmatched_Plan_Check()

mainQry = "select count(*) from (Select distinct i.PPO_Plan, i.client_code, i.NetChoice FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers i " & _
    "left JOIN Client_Plan p ON i.PPO_Plan = p.PPO_Plan " & _
    "AND i.client_code = p.client AND i.NetChoice=p.NetChoice where p.PPO_Plan is null) a where len(isnull(a.PPO_Plan,space(0)))<>0 AND a.PPO_Plan<>'Unknown'"
x = ExecuteSQL(mainQry, rscol, rsmodal)

If Trim(rscol(0, 0)) > 0 Then
    Screen.MousePointer = vbDefault
    frmPlan.Show 1
    '20120615 - how do we get goto aborted now?
    'If flgAbort <> "N" Then GoTo Aborted
    Screen.MousePointer = vbHourglass
End If

DoEvents
Screen.MousePointer = vbDefault
'x = ShortDelay()
Screen.MousePointer = vbHourglass


End Function

Function Iroute_Logic()
'20120615 - not tested
If flgIRoute = "Y" Then
'****** pse006 xxxxxx ***************
' blank out plan for repriced and T1 claims, this will prevent further processing of these records.
' the CHEKKA Plan is retained as the original
mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET PPO_Code=space(0), lookup_result='Repriced', PPO_Plan=space(0) WHERE isnull(Net_Pay,0)>0"
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'If Len(spErr) > 0 Then GoTo SP_SQL_Error

'20140113 - see comment below.
'**** DJS - 20080812
'    "WHERE [85_SSN_TIN]='390806395' AND Original_PPO = 'MAN' AND " & _
'**** we have to change MAN to GO3 since Global doesn't refer to it as MAN
mainQry = "UPDATE i SET PPO_Code=space(0), lookup_result='Manitowoc_Rule', PPO_Plan=space(0) " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers i JOIN Client_Plan p ON " & _
    "i.ppo_plan=p.ppo_plan AND original_ppo=ppo_match " & _
    "WHERE [85_SSN_TIN]='390806395' AND Original_PPO = 'GO3' AND " & _
    "isnull(lookup_result,space(0)) <> 'Repriced' AND " & _
    "(convert(datetime,isnull(Service_From,getdate()),212) between " & _
    "convert(datetime,isnull(eff,'20040101'),212) and " & _
    "convert(datetime,isnull(trm,'20101231'),212))"
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'If Len(spErr) > 0 Then GoTo SP_SQL_Error

'20131008 - djs
'orig:  mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET lookup_result='NonPar(T1)', PPO_Plan=space(0) WHERE HCP13Segment='T1'"
'this is to account for T1 - T6
mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET " & _
          "lookup_result='NonPar(T1)', PPO_Plan=space(0) " & _
          "WHERE HCP13Segment='T1' or HCP13Segment='T2' or HCP13Segment='T3' or HCP13Segment='T4' or HCP13Segment='T5' or HCP13Segment='T6' "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20120615 - how do we error?
'If Len(spErr) > 0 Then GoTo SP_SQL_Error

'******** hardcoded **********
mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET CheckExternal='Not_Sent', lookup_result='Special-No Loc', PPO_Plan=space(0), PPO_Code=space(0) " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "WHERE isnull(No_Loc,space(0))='Y' AND PPO_Plan IN('107TCHA','107SMMB','107SMMN','107STCA','STCB','SMMBB','SMMNB')"
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20120615 - how do we error?
'If Len(spErr) > 0 Then GoTo SP_SQL_Error

mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET PPO_Code='PHN', lookup_result='Special-St.Nick', PPO_Plan=space(0), CheckExternal=space(0) WHERE bli_key IN(" & _
    "SELECT  bli_key FROM " & STRCLIENT_CODE & ".dbo.chekka JOIN Client_Plan ON Client_Code = Client And " & STRCLIENT_CODE & ".dbo.chekka.PPO_Plan = Client_Plan.PPO_Plan And " & STRCLIENT_CODE & ".dbo.chekka.NetChoice = Client_Plan.NetChoice " & _
    "WHERE ord<99 AND (convert(datetime,isnull(service_from,getdate()),212) between convert(datetime,isnull(eff,'20040101'),212) and " & _
    "convert(datetime,isnull(trm,'20101231'),212)) and ppo_match = 'phn' AND [85_ssn_tin]='390808480')"
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20120615 - how do we error?
'If Len(spErr) > 0 Then GoTo SP_SQL_Error

mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET PPO_Code='', lookup_result='Special-Other', PPO_Plan=space(0), CheckExternal=space(0) " & _
    "WHERE [85_ssn_tin] IN('351738708','352007327','351107009') AND in_file like '%u%'"
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20120615 - how do we error?
'If Len(spErr) > 0 Then GoTo SP_SQL_Error

'******end  pse006 xxxxxx ***************

    Call IRoute
    '20120615 - how do we error?
    'If Len(spErr) > 0 Then GoTo SP_SQL_Error
'****** pse006 xxxxxx ***************
mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET PPO_Code=Original_PPO, PPO_Plan='Repriced', Lookup_result='Repriced' WHERE isnull(Net_Pay,0)>0"
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20120615 - how do we error?
'If Len(spErr) > 0 Then GoTo SP_SQL_Error

'***** Hardcoded **************
mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET PPO_Code='FAB', Lookup_result='Special-FAB/100EPDA' WHERE Original_PPO='FAB' AND PPO_Plan='100EPDA'"
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20120615 - how do we error?
'If Len(spErr) > 0 Then GoTo SP_SQL_Error
'***** end Hardcoded **************

If InStr(1, inputFile, "H") > 0 Then
    'x = ExecuteSP("Prairie_H_Repriced", spErr)
    x = ExecuteSP("Prairie_H_Repriced" & "'" & strDB & "'", spErr)
    '20120615 - how do we error?
    'If x = 2 Then GoTo SP_SQL_Error
End If
If InStr(1, inputFile, "U") > 0 Then
    'x = ExecuteSP("Prairie_U_Repriced", spErr)
    x = ExecuteSP("Prairie_U_Repriced" & "'" & strDB & "'", spErr)
    '20120615 - how do we error?
    'If x = 2 Then GoTo SP_SQL_Error
End If



'******end  pse006 xxxxxx ***************

    mainQry = "UPDATE c SET c.bli=i.bli_id, c.new_ppo = i.PPO_code,c.lookup_result=i.lookup_result, " & _
        "c.release_flag=i.release_flag, c.zp4_addr1=i.zp4_addr1, c.zp4_city=i.zp4_city, c.zp4_state=i.zp4_state, " & _
        "c.zp4_zip=i.zp4_zip, c.zp4_county=i.zp4_county, c.zp4_county_fa=i.zp4_county_fa, c.zp4_state_fa=i.zp4_state_fa, c.HCP04=i.HCP04 " & _
        "FROM " & STRCLIENT_CODE & ".dbo.chekka c JOIN " & STRCLIENT_CODE & ".dbo.inbound_edi_providers i ON c.bli_key=i.bli_key"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20120615 - how do we error?
    'If Len(spErr) > 0 Then GoTo SP_SQL_Error

End If

End Function

Function Update_bli_in_Chekka()

'20130206 - this is not being called on recs when we repair or swap (ignore?) for some reason,
'we are going to apply it here, just in case.
            mainQry = "UPDATE i SET i.BLI_ID= " & _
            "CASE Left(i.bli_id,1) WHEN 'I' THEN " & _
            "'IBLIerror' + cast(i.BLI_Key as varchar) + rtrim(left(s.err_type,5)) " & _
            "ELSE 'BLIerror' + cast(i.BLI_Key as varchar) + rtrim(left(s.err_type,5)) END " & _
            "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers i JOIN " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers s ON " & _
            "i.BLI_ID=s.BLI_ID AND i.PPO_Code=s.Original_PPO AND i.Effective_Date=s.Effective_Date AND i.Termination_Date=s.Termination_Date " & _
            "WHERE s.Err_resolution IN(2,4)"
            x = ExecuteSQL2(mainQry, spErr, sqlRow)
            'If Len(spErr) > 0 Then GoTo SP_SQL_Error

            mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers SET BLI_ID= " & _
            "CASE Left(bli_id,1) WHEN 'I' THEN " & _
            "'IBLIerror' + cast(BLI_Key as varchar) + rtrim(left(err_type,5)) " & _
            "ELSE 'BLIerror' + cast(BLI_Key as varchar) + rtrim(left(err_type,5)) END, Err_resolution=4 " & _
            "WHERE Err_resolution IN(2,4)"
            x = ExecuteSQL2(mainQry, spErr, sqlRow)

            mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers SET match_prv = null, match_net = null " & _
            "WHERE Err_resolution = 4"
            x = ExecuteSQL2(mainQry, spErr, sqlRow)
'end 20130206

mainQry = "UPDATE c SET c.bli=i.bli_id FROM " & STRCLIENT_CODE & ".dbo.chekka c JOIN " & STRCLIENT_CODE & ".dbo.inbound_edi_providers i ON " & _
    "c.bli_key=i.bli_key WHERE i.bli_id LIKE '%LIerror%'"
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'If Len(spErr) > 0 Then GoTo SP_SQL_Error

End Function

Function Truncate_tables_for_flgSkipNames()

If flgSkipNames = "Y" Then
    mainQry = "TRUNCATE TABLE  " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    'If Len(spErr) > 0 Then GoTo SP_SQL_Error

    mainQry = "TRUNCATE TABLE  " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    'If Len(spErr) > 0 Then GoTo SP_SQL_Error

    mainQry = "TRUNCATE TABLE  " & STRCLIENT_CODE & ".dbo.Outbound_EDI_Providers"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    'If Len(spErr) > 0 Then GoTo SP_SQL_Error

'    mainQry = "SET IDENTITY_INSERT Inbound_EDI_Providers ON " & _
    "INSERT INTO Inbound_EDI_Providers " & _
    "([Sub_Entity_Code],[Sub_Type],[Sub_Name],[Sub_ID_Code_Qual],[Sub_ID_Code],[Sub_Entity_Code40]," & _
    "[Sub_Type40],[Sub_Name40],[Sub_ID_Code_Qual40],[Sub_ID_Code40],[Tel_Number],[Fax_Number],[85_Entity_ID_Code],[85_Type],[85_Last_org],[85_First],[85_Middle]," & _
    "[85_Prefix],[85_Suffix],[85_ID_Code_Qual],[85_SSN_TIN],[85_Addr1],[85_Addr2],[85_City],[85_State],[85_Zip],[85_Country],[BLI_ID],[Claim_Num],[82_Entity_ID_Code]," & _
    "[82_Type],[82_Last_org],[82_First],[82_Middle],[82_Prefix],[82_Suffix],[PRV_Degree],[Spec_Code],[Medicare_Number],[Medicaid_Number],[UPIN_Number],[Effective_Date],[Termination_Date],[PPO_Code],[FA_Entity_ID_Code],[FA_Type],[FA_Last_Org],[FA_Addr1],[FA_Addr2],[FA_City],[FA_State],[FA_Zip],[FA_Country],[Pos]," & _
    "[ZP4_Addr1],[ZP4_City],[ZP4_State],[ZP4_Zip],[ZP4_Zip4],[ZP4_County],[ZP4_leftovers],[ZP4_DPVConfirm],[ZP4_Addr2],[ZP4_Errors],[BLI_Key],[ZP4_Addr1_FA],[ZP4_City_FA],[ZP4_State_FA],[ZP4_Zip_FA],[ZP4_Zip4_FA],[ZP4_County_FA],[ZP4_leftovers_FA],[ZP4_DPVConfirm_FA],[ZP4_Errors_FA],[Client_Code],[In_File],[Net_Pay],[Discount]," & _
    "[HCP13Segment],[CheckExternal],err_type,err_resolution,bli_last_org,HCP01,Service_From,Service_To, REF_D9) " & _
    "SELECT [Sub_Entity_Code],[Sub_Type],[Sub_Name],[Sub_ID_Code_Qual],[Sub_ID_Code],[Sub_Entity_Code40]," & _
    "[Sub_Type40],[Sub_Name40],[Sub_ID_Code_Qual40],[Sub_ID_Code40],[Tel_Number],[Fax_Number],[85_Entity_ID_Code],[85_Type],[85_Last_org],[85_First],[85_Middle]," & _
    "[85_Prefix],[85_Suffix],[85_ID_Code_Qual],[85_SSN_TIN],[85_Addr1],[85_Addr2],[85_City],[85_State],[85_Zip],[85_Country],[BLI_ID],[Claim_Num],[82_Entity_ID_Code]," & _
    "[82_Type],[82_Last_org],[82_First],[82_Middle],[82_Prefix],[82_Suffix],[PRV_Degree],[Spec_Code],[Medicare_Number],[Medicaid_Number],[UPIN_Number],[Effective_Date],[Termination_Date],[PPO_Code],[FA_Entity_ID_Code],[FA_Type],[FA_Last_Org],[FA_Addr1],[FA_Addr2],[FA_City],[FA_State],[FA_Zip],[FA_Country],[Pos]," & _
    "[ZP4_Addr1],[ZP4_City],[ZP4_State],[ZP4_Zip],[ZP4_Zip4],[ZP4_County],[ZP4_leftovers],[ZP4_DPVConfirm],[ZP4_Addr2],[ZP4_Errors],[BLI_Key],[ZP4_Addr1_FA],[ZP4_City_FA],[ZP4_State_FA],[ZP4_Zip_FA],[ZP4_Zip4_FA],[ZP4_County_FA],[ZP4_leftovers_FA],[ZP4_DPVConfirm_FA],[ZP4_Errors_FA],[Client_Code],[In_File],[Net_Pay],[Discount]," & _
    "[HCP13Segment],[CheckExternal],err_type,err_resolution,bli_last_org,HCP01,Service_From,Service_To, REF_D9 FROM NoName_EDI_Providers " & _
    "SET IDENTITY_INSERT Inbound_EDI_Providers OFF"
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'    If Len(spErr) > 0 Then GoTo SP_SQL_Error

    mainQry = "TRUNCATE TABLE  " & STRCLIENT_CODE & ".dbo.NoName_EDI_Providers"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'    If Len(spErr) > 0 Then GoTo SP_SQL_Error

    Call Parsing_Routines
'    If Len(spErr) > 0 Then GoTo SP_SQL_Error
    Call keywords
'    If Len(spErr) > 0 Then GoTo SP_SQL_Error
    Call UpdateDegree
'    If Len(spErr) > 0 Then GoTo SP_SQL_Error

'20150130
Call Place_of_Service_Lookup_inbound

    Call CreateBLI
'    If Len(spErr) > 0 Then GoTo SP_SQL_Error
    Call PopulateSecondary
    '20140310 - when do we get here?
'    If Len(spErr) > 0 Then GoTo SP_SQL_Error

    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.NoName_EDI_Providers " & _
        "SELECT * FROM Secondary_EDI_Providers"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'    If Len(spErr) > 0 Then GoTo SP_SQL_Error

End If

End Function

Function ACS_External_Lookups()
'20150213 - make ACS specific
If UCase(STRCLIENT_CODE) = "ACS158" Then


'20140624 - copy calls to ACS External Lookups

'20130620 - instead, we will do new test matching
'Call ACS_External_Matching
mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
          "set " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.original_ppo = " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130529 - end

'20150219 - only if we are doing external lookups
If UCase(STRCLIENT_CODE) = "ACS158" And (Len(flgPPO_Routing) > 0) Then
'20150219 - end

'20230824 - new matching based on TIN and NPI.
'20231024 - comment out, not live yet.
'Call ACS_External_BCN_Matching_CLM08_TIN_NPI
'20230824 - end

'20131205 - BCN matching - Dental only.
Call ACS_External_BCN_Matching_CLM08
'20231024 - comment out, not live yet.
'Call ACS_External_BCN_Matching_CLM08_New_Match
'20131205 - end

'20131205 - BCN matching - Dental only.
'Call ACS_External_BCN_Matching_CLM08_rev
'20131205 - end

'20131219 - We get a better match based on the above for BCN than this.
'so we are commenting this out - as of Jan 1, 2014
Call ACS_External_Matching_Test 'this is just for BCN
'20231024 - comment out, not live yet.
'Call ACS_External_Matching_Test_New_Match 'this is just for BCN

Call ACS_External_NPI_BCN_Test 'this is just for BCN - 20140206
'20231024 - comment out, not live yet.
'Call ACS_External_NPI_BCN_Test_New_Match 'this is just for BCN - 20140206
Call ACS_External_Matching_MAR_MEA 'this is just for MAR and MEA
Call ACS_External_Matching
'20130822
Call ACS_Zip_Matching
'20130822 - end
'20121107 - end

'20230906 - lets insert those records back in:
'20231024 - comment out, not live yet.
'Call ACS_External_NPI_BCN_Test_New_Match_Returned_to_Inbound
'20230906 - end

'20141030 - ACS doesnt want BCBSNC if its not one of the BLUE_ files
'20141201 - we left off the possibility of it matching on BCB in addition to BCN. Added the 'OR' bit.
If UCase(STRCLIENT_CODE) = "ACS158" And (Left(Right(GS_8, 5), 3) = "224" Or Left(Right(GS_8, 5), 3) = "097") And flgPrePend_PRV = "" Then
mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET " & _
          "UPIN_Number = '', PPO_Code = '', original_ppo = '', " & _
          "effective_date = '20090101', termination_Date = '999999999', FA_Country = '' " & _
          "where (PPO_Code = 'BCN' or PPO_Code = 'BCB') "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
End If

If UCase(spErr) Like "*DUPLICATE*" Then
spErr = ""
End If

'End If
'20141030 - end



'20131002 - call GOV NPI spec lookup
'Stop
Call Grandslam_Table_Specialty
Call Gov_NPI_Spec
'20131002 - end call GOV NPI
Re_Process:
        Screen.MousePointer = vbHourglass

'20130507
DoEvents

'20191220 - comment this out, need to differenciate between dup and legit entries.
'20131212
'mainQry = "delete from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
          "where (upper(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code) = 'NONPAR' or " & _
          "upper(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code) = '') " & _
          "and " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.bli_key in (" & _
          "select bli_key from " & STRCLIENT_CODE & ".dbo.inbound_EDI_providers where upper(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code) <> 'NONPAR' and " & _
          "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code <> '') "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20131212
'20191220


'20191220
'20131212
mainQry = "delete from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
          "where (upper(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code) = 'NONPAR' or " & _
          "upper(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code) = '') and [82_type] <> 'DUP' " & _
          "and " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.bli_key in (" & _
          "select bli_key from " & STRCLIENT_CODE & ".dbo.inbound_EDI_providers where upper(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code) <> 'NONPAR' and " & _
          "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code <> '' and [82_type] <> 'DUP') "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

mainQry = "delete from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
          "where (upper(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code) = 'NONPAR' or " & _
          "upper(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code) = '') and [82_type] = 'DUP' " & _
          "and " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.bli_key in (" & _
          "select bli_key from " & STRCLIENT_CODE & ".dbo.inbound_EDI_providers where upper(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code) <> 'NONPAR' and " & _
          "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code <> '' and [82_type] = 'DUP') "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20131212
'20191220




End If
'20150213 - end of ACS specific logic

'20150219 - only if we are doing external lookups
End If
'20150219 - end

End Function
Function ACS_External_BCN_Matching_CLM08_pre_20230416()
'20130624 - only if it's a dental

'If STRCLIENT_CODE = "ACS158" And (Left(Right(GS_8, 5), 3) = "224" Or Left(Right(GS_8, 5), 3) = "097") And flg_CLM08 = "Y" Then
If STRCLIENT_CODE = "ACS158" And (Left(Right(GS_8, 5), 3) = "224" Or Left(Right(GS_8, 5), 3) = "097") Then

'20150330
shConn.Execute "CREATE VIEW [dbo].[View_ACS_External_" & STRCLIENT_CODE & "] AS " & _
            "SELECT prv_misc14, prv_fee_sched, prv_eff_date, prv_trm_date, prv_ppo, prv_tin, prv_last_name, prv_first_name, prv_state " & _
            "From " & STRCLIENT_CODE & ".[dbo].ACS_External_Provider_Lookup " & _
            "where len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0' and " & _
            "ACS158.dbo." & flgPPO_Routing & ".prv_state = 'NC' and (ACS158.dbo." & flgPPO_Routing & ".prv_ppo = 'BCB' or ACS158.dbo." & flgPPO_Routing & ".prv_ppo = 'BCN') " & _
            "GROUP BY prv_last_name, prv_first_name, prv_eff_date, prv_misc14, prv_fee_sched, prv_trm_date, prv_ppo, prv_tin, prv_state "
            
'20140121 - made 85_country get updated to "ACS158.dbo." & flgPPO_Routing & ".PRV_misc14" for BCN
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], dbo.[View_ACS_External_" & STRCLIENT_CODE & "].PRV_Misc14 , " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, dbo.[View_ACS_External_" & STRCLIENT_CODE & "].prv_Fee_Sched, dbo.[View_ACS_External_" & STRCLIENT_CODE & "].PRV_eff_date,  " & _
    "dbo.[View_ACS_External_" & STRCLIENT_CODE & "].PRV_trm_date, dbo.[View_ACS_External_" & STRCLIENT_CODE & "].prv_ppo, " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, 'FA_2', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join dbo.[View_ACS_External_" & STRCLIENT_CODE & "] on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = dbo.[View_ACS_External_" & STRCLIENT_CODE & "].PRV_TIN AND " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_lAST_ORG] = dbo.[View_ACS_External_" & STRCLIENT_CODE & "].PRV_LAST_NAME AND " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST] = dbo.[View_ACS_External_" & STRCLIENT_CODE & "].PRV_FIRST_NAME AND " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_State_FA] = dbo.[View_ACS_External_" & STRCLIENT_CODE & "].PRV_State " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) > '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "len(dbo.[View_ACS_External_" & STRCLIENT_CODE & "].PRV_FIRST_NAME) > '0' and " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_State_FA] = 'NC' and " & _
    "(dbo.[View_ACS_External_" & STRCLIENT_CODE & "].PRV_PPO = 'BCN' or dbo.[View_ACS_External_" & STRCLIENT_CODE & "].PRV_PPO = 'BCB') AND " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.service_to is null " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20150330 - drop that view
shConn.Execute "DROP VIEW [dbo].[View_ACS_External_" & STRCLIENT_CODE & "]"

'20141229 - added "or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB'"
End If
End Function
Function ACS_External_BCN_Matching_CLM08_TIN_NPI()
'20130624 - only if it's a dental

'lets clear our table to be safe
mainQry = "truncate table " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match "
x = ExecuteSQL2(mainQry, spErr, sqlRow)


'If STRCLIENT_CODE = "ACS158" And (Left(Right(GS_8, 5), 3) = "224" Or Left(Right(GS_8, 5), 3) = "097") And flg_CLM08 = "Y" Then
If STRCLIENT_CODE = "ACS158" And (Left(Right(GS_8, 5), 3) = "224" Or Left(Right(GS_8, 5), 3) = "097") Then

'20230824
' we will want to hit the new table : getting with Brent to get samples to populate for testing:
'ACS_External_BCBS_NPI_Lookup
'we will match to that table, retrieve the information, and remove from further lookups.

'20230824 - end
'20150330
'20230406 - made it say "max(prv_eff_date)" instead of "prv_eff_date"
'shConn.Execute "CREATE VIEW [dbo].[View_ACS_External_" & STRCLIENT_CODE & "] AS " & _
            "SELECT prv_misc14, prv_fee_sched, max(prv_eff_date) as prv_eff_date, prv_trm_date, prv_ppo, prv_tin, prv_last_name, prv_first_name, prv_state " & _
            "From " & STRCLIENT_CODE & ".[dbo].ACS_External_Provider_Lookup " & _
            "where len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0' and " & _
            "ACS158.dbo." & flgPPO_Routing & ".prv_state = 'NC' and (ACS158.dbo." & flgPPO_Routing & ".prv_ppo = 'BCB' or ACS158.dbo." & flgPPO_Routing & ".prv_ppo = 'BCN') " & _
            "and prv_eff_date = (select max(ACS158.dbo.ACS_External_Provider_Lookup.prv_eff_date) From ACS158.dbo.ACS_External_Provider_Lookup " & _
            "where (len(ACS158.dbo.ACS_External_Provider_Lookup.PRV_FIRST_NAME) > '0' and " & _
            "ACS158.dbo.ACS_External_Provider_Lookup.prv_state = 'NC' and (ACS158.dbo.ACS_External_Provider_Lookup.prv_ppo = 'BCB' " & _
            "or ACS158.dbo.ACS_External_Provider_Lookup.prv_ppo = 'BCN')) " & _
            ") " & _
            "GROUP BY prv_last_name, prv_first_name, prv_eff_date, prv_misc14, prv_fee_sched, prv_trm_date, prv_ppo, prv_tin, prv_state "

            
'20140121 - made 85_country get updated to "ACS158.dbo." & flgPPO_Routing & ".PRV_misc14" for BCN
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) "
    
mainQry = mainQry + " select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Country] , " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, " & STRCLIENT_CODE & ".dbo.ACS_External_BCBS_NPI_Lookup.FeeName, " & STRCLIENT_CODE & ".dbo.ACS_External_BCBS_NPI_Lookup.EffDate,  " & _
    "" & STRCLIENT_CODE & ".dbo.ACS_External_BCBS_NPI_Lookup.TermDate, 'BCB', " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, 'FA_2', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent "

mainQry = mainQry + " From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join " & STRCLIENT_CODE & ".dbo.ACS_External_BCBS_NPI_Lookup on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI] = " & STRCLIENT_CODE & ".dbo.ACS_External_BCBS_NPI_Lookup.Type1NPI AND " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_NPI] = " & STRCLIENT_CODE & ".dbo.ACS_External_BCBS_NPI_Lookup.Type2NPI " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) > '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    " " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.service_to is null " & _
    " SET IDENTITY_INSERT Inbound_EDI_Providers_BCBS_NPI_Match OFF "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)


'20230828 that was on NPI1 and NPI2, that worked well, lets delete those:
mainQry = "delete from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_key " & _
          "in (select BLI_Key from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20230828 - done deleting. - where did the extra records come from?

'lets check to see if they are they same b/c bad data....
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) "
    
mainQry = mainQry + " select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Country] , " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, " & STRCLIENT_CODE & ".dbo.ACS_External_BCBS_NPI_Lookup.FeeName, " & STRCLIENT_CODE & ".dbo.ACS_External_BCBS_NPI_Lookup.EffDate,  " & _
    "" & STRCLIENT_CODE & ".dbo.ACS_External_BCBS_NPI_Lookup.TermDate, 'BCB', " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, 'FA_2', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent "

mainQry = mainQry + " From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join " & STRCLIENT_CODE & ".dbo.ACS_External_BCBS_NPI_Lookup on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI] = " & STRCLIENT_CODE & ".dbo.ACS_External_BCBS_NPI_Lookup.Type1NPI " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) > '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    " " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.service_to is null " & _
    " SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match OFF "
    '20230830 - removed this matching criteria.  We will just search on that one 82 code
    '    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_NPI] = " & STRCLIENT_CODE & ".dbo.ACS_External_BCBS_NPI_Lookup.Type1NPI "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20230828 - end NPI1 and NPI2 are same and we have a name.
'now lets delete again...
mainQry = "delete from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_key " & _
          "in (select BLI_Key from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)


'20230905 - commenting this out
'20230828 do we need to do the same for the facility only records?  I'd say yes.
'mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) "
    
'mainQry = mainQry + " select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Country] , " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, " & STRCLIENT_CODE & ".dbo.ACS_External_BCBS_NPI_Lookup.FeeName, " & STRCLIENT_CODE & ".dbo.ACS_External_BCBS_NPI_Lookup.EffDate,  " & _
    "" & STRCLIENT_CODE & ".dbo.ACS_External_BCBS_NPI_Lookup.TermDate, 'BCB', " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, 'FA_2', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent "

'mainQry = mainQry + " From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join " & STRCLIENT_CODE & ".dbo.ACS_External_BCBS_NPI_Lookup on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_NPI] = " & STRCLIENT_CODE & ".dbo.ACS_External_BCBS_NPI_Lookup.Type2NPI " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) = '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    " " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.service_to is null " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match OFF"
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20230905 - done with commenting out.
    'this one is still erroring.
'how did we do?

mainQry = "delete from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_key " & _
          "in (select BLI_Key from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'we have to move these back to the inbound table after other matching is done, or maybe I insert into here each time to ensure no multiple matching...


'20230828 - removed the following b/c we are only doing facilities here
'    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI] = dbo.ACS_External_BCBS_NPI_Lookup.Type2NPI AND "


'20230828 - removed the tin matching, we aren't doing that here (yet, just NPI)
'    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS_External_BCBS_NPI_Lookup.PRV_TIN AND "

'20150330 - drop that view
'shConn.Execute "DROP VIEW [dbo].[View_ACS_External_" & STRCLIENT_CODE & "]"

'20141229 - added "or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB'"
End If
End Function

Function ACS_External_BCN_Matching_CLM08_New_Match()
'20130624 - only if it's a dental

'If STRCLIENT_CODE = "ACS158" And (Left(Right(GS_8, 5), 3) = "224" Or Left(Right(GS_8, 5), 3) = "097") And flg_CLM08 = "Y" Then
If STRCLIENT_CODE = "ACS158" And (Left(Right(GS_8, 5), 3) = "224" Or Left(Right(GS_8, 5), 3) = "097") Then

'20150330
'20230406 - made it say "max(prv_eff_date)" instead of "prv_eff_date"
shConn.Execute "CREATE VIEW [dbo].[View_ACS_External_" & STRCLIENT_CODE & "] AS " & _
            "SELECT prv_misc14, prv_fee_sched, max(prv_eff_date) as prv_eff_date, prv_trm_date, prv_ppo, prv_tin, prv_last_name, prv_first_name, prv_state " & _
            "From " & STRCLIENT_CODE & ".[dbo].ACS_External_Provider_Lookup " & _
            "where len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0' and " & _
            "ACS158.dbo." & flgPPO_Routing & ".prv_state = 'NC' and (ACS158.dbo." & flgPPO_Routing & ".prv_ppo = 'BCB' or ACS158.dbo." & flgPPO_Routing & ".prv_ppo = 'BCN') " & _
            "and prv_eff_date = (select max(ACS158.dbo.ACS_External_Provider_Lookup.prv_eff_date) From ACS158.dbo.ACS_External_Provider_Lookup " & _
            "where (len(ACS158.dbo.ACS_External_Provider_Lookup.PRV_FIRST_NAME) > '0' and " & _
            "ACS158.dbo.ACS_External_Provider_Lookup.prv_state = 'NC' and (ACS158.dbo.ACS_External_Provider_Lookup.prv_ppo = 'BCB' " & _
            "or ACS158.dbo.ACS_External_Provider_Lookup.prv_ppo = 'BCN')) " & _
            ") " & _
            "GROUP BY prv_last_name, prv_first_name, prv_eff_date, prv_misc14, prv_fee_sched, prv_trm_date, prv_ppo, prv_tin, prv_state "
            
'20140121 - made 85_country get updated to "ACS158.dbo." & flgPPO_Routing & ".PRV_misc14" for BCN

'20230829 - we are going to insert into our new Inbound_EDI_Providers_BCBS_NPI_Match table, and delete from inbound.
'mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
'    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers "

mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], dbo.[View_ACS_External_" & STRCLIENT_CODE & "].PRV_Misc14 , " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, dbo.[View_ACS_External_" & STRCLIENT_CODE & "].prv_Fee_Sched, dbo.[View_ACS_External_" & STRCLIENT_CODE & "].PRV_eff_date,  " & _
    "dbo.[View_ACS_External_" & STRCLIENT_CODE & "].PRV_trm_date, dbo.[View_ACS_External_" & STRCLIENT_CODE & "].prv_ppo, " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, 'FA_2', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join dbo.[View_ACS_External_" & STRCLIENT_CODE & "] on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = dbo.[View_ACS_External_" & STRCLIENT_CODE & "].PRV_TIN AND " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_lAST_ORG] = dbo.[View_ACS_External_" & STRCLIENT_CODE & "].PRV_LAST_NAME AND " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST] = dbo.[View_ACS_External_" & STRCLIENT_CODE & "].PRV_FIRST_NAME AND " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_State_FA] = dbo.[View_ACS_External_" & STRCLIENT_CODE & "].PRV_State " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) > '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "len(dbo.[View_ACS_External_" & STRCLIENT_CODE & "].PRV_FIRST_NAME) > '0' and " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_State_FA] = 'NC' and " & _
    "(dbo.[View_ACS_External_" & STRCLIENT_CODE & "].PRV_PPO = 'BCN' or dbo.[View_ACS_External_" & STRCLIENT_CODE & "].PRV_PPO = 'BCB') AND " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.service_to is null " & _
    " SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match OFF "
    '"SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20230829 - we added, lets delete
mainQry = "delete from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_key " & _
          "in (select BLI_Key from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20230829 - end


'20150330 - drop that view
shConn.Execute "DROP VIEW [dbo].[View_ACS_External_" & STRCLIENT_CODE & "]"

'20141229 - added "or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB'"
End If
End Function
Function ACS_External_BCN_Matching_CLM08()
'20130624 - only if it's a dental

'If STRCLIENT_CODE = "ACS158" And (Left(Right(GS_8, 5), 3) = "224" Or Left(Right(GS_8, 5), 3) = "097") And flg_CLM08 = "Y" Then
If STRCLIENT_CODE = "ACS158" And (Left(Right(GS_8, 5), 3) = "224" Or Left(Right(GS_8, 5), 3) = "097") Then

'20150330
'20230406 - made it say "max(prv_eff_date)" instead of "prv_eff_date"
shConn.Execute "CREATE VIEW [dbo].[View_ACS_External_" & STRCLIENT_CODE & "] AS " & _
            "SELECT prv_misc14, prv_fee_sched, max(prv_eff_date) as prv_eff_date, prv_trm_date, prv_ppo, prv_tin, prv_last_name, prv_first_name, prv_state " & _
            "From " & STRCLIENT_CODE & ".[dbo].ACS_External_Provider_Lookup " & _
            "where len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0' and " & _
            "ACS158.dbo." & flgPPO_Routing & ".prv_state = 'NC' and (ACS158.dbo." & flgPPO_Routing & ".prv_ppo = 'BCB' or ACS158.dbo." & flgPPO_Routing & ".prv_ppo = 'BCN') " & _
            "and prv_eff_date = (select max(ACS158.dbo.ACS_External_Provider_Lookup.prv_eff_date) From ACS158.dbo.ACS_External_Provider_Lookup " & _
            "where (len(ACS158.dbo.ACS_External_Provider_Lookup.PRV_FIRST_NAME) > '0' and " & _
            "ACS158.dbo.ACS_External_Provider_Lookup.prv_state = 'NC' and (ACS158.dbo.ACS_External_Provider_Lookup.prv_ppo = 'BCB' " & _
            "or ACS158.dbo.ACS_External_Provider_Lookup.prv_ppo = 'BCN')) " & _
            ") " & _
            "GROUP BY prv_last_name, prv_first_name, prv_eff_date, prv_misc14, prv_fee_sched, prv_trm_date, prv_ppo, prv_tin, prv_state "
            
'20140121 - made 85_country get updated to "ACS158.dbo." & flgPPO_Routing & ".PRV_misc14" for BCN
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], dbo.[View_ACS_External_" & STRCLIENT_CODE & "].PRV_Misc14 , " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, dbo.[View_ACS_External_" & STRCLIENT_CODE & "].prv_Fee_Sched, dbo.[View_ACS_External_" & STRCLIENT_CODE & "].PRV_eff_date,  " & _
    "dbo.[View_ACS_External_" & STRCLIENT_CODE & "].PRV_trm_date, dbo.[View_ACS_External_" & STRCLIENT_CODE & "].prv_ppo, " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, 'FA_2', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join dbo.[View_ACS_External_" & STRCLIENT_CODE & "] on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = dbo.[View_ACS_External_" & STRCLIENT_CODE & "].PRV_TIN AND " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_lAST_ORG] = dbo.[View_ACS_External_" & STRCLIENT_CODE & "].PRV_LAST_NAME AND " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST] = dbo.[View_ACS_External_" & STRCLIENT_CODE & "].PRV_FIRST_NAME AND " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_State_FA] = dbo.[View_ACS_External_" & STRCLIENT_CODE & "].PRV_State " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) > '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "len(dbo.[View_ACS_External_" & STRCLIENT_CODE & "].PRV_FIRST_NAME) > '0' and " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_State_FA] = 'NC' and " & _
    "(dbo.[View_ACS_External_" & STRCLIENT_CODE & "].PRV_PPO = 'BCN' or dbo.[View_ACS_External_" & STRCLIENT_CODE & "].PRV_PPO = 'BCB') AND " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.service_to is null " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20150330 - drop that view
shConn.Execute "DROP VIEW [dbo].[View_ACS_External_" & STRCLIENT_CODE & "]"

'20141229 - added "or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB'"
End If
End Function


Function ACS_BCN_Override_License()
'20140220 - BCN License is taking over on other PAR recs w/ same key
If UCase(STRCLIENT_CODE) = "ACS158" Then

mainQry = "Update a " & _
          "set a.[85_country] = b.[85_country]" & _
          "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers AS a INNER JOIN " & _
          "" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers AS b ON a.BLI_ID = b.BLI_ID " & _
          "WHERE ((a.PPO_Code <> 'BCN') AND (b.PPO_Code = 'BCN')) and ((a.PPO_Code <> 'BCB') AND (b.PPO_Code = 'BCB'))  "

'20141229 orig = "WHERE (a.PPO_Code <> 'BCN') AND (b.PPO_Code = 'BCN') "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If

End Function

Function ACS_External_BCN_Matching_CLM08_rev()
'20130624 - only if it's a dental
'20131219 - we are making this the BCN match for dentals, regardless if for CLM08 logic.
'If STRCLIENT_CODE = "ACS158" And (Left(Right(GS_8, 5), 3) = "224" Or Left(Right(GS_8, 5), 3) = "097") And flg_CLM08 = "Y" Then
If STRCLIENT_CODE = "ACS158" And (Left(Right(GS_8, 5), 3) = "224" Or Left(Right(GS_8, 5), 3) = "097") Then

'20140121 - made 85_country get updated to "ACS158.dbo." & flgPPO_Routing & ".PRV_misc14" for BCN
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], ACS158.dbo." & flgPPO_Routing & ".PRV_Misc14 , " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date,  " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, 'FA_2', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST] = ACS158.dbo." & flgPPO_Routing & ".PRV_LAST_NAME AND " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_last_org] = ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME AND " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_State_FA] = ACS158.dbo." & flgPPO_Routing & ".PRV_State " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) > '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0' and " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_State_FA] = 'NC' and " & _
    "(ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB') AND " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.service_to is null " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20150114
'If UCase(spErr) Like "*DUPLICATE KEY WAS IGNORE*" Then
'    spErr = ""
'End If
'20141229 - added "or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB'"

End If
End Function

Function ACS_External_Matching_Test_pre_20230416()
'20130624 - only if it's a dental
'20140107 - doing this regardless if for clm08
'If UCase(STRCLIENT_CODE) = "ACS158" And (Left(Right(GS_8, 5), 3) = "224" Or Left(Right(GS_8, 5), 3) = "097") And flg_CLM08 <> "Y" Then

If UCase(STRCLIENT_CODE) = "ACS158" And (Left(Right(GS_8, 5), 3) = "224" Or Left(Right(GS_8, 5), 3) = "097") Then

' 1) we'll make a key off location (thats different)
flgClientBilling = "3"
        Call CreateBLI
        'If Len(spErr) > 0 Then GoTo SP_SQL_Error
' 1a) match on location key - only
'20130624 - match steps
'20140402 - comment out update of service_from with bli_id
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set service_from = bli_id"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130624 - end

'20140121 - made 85_country get updated to "ACS158.dbo." & flgPPO_Routing & ".PRV_Misc14" for BCN
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], ACS158.dbo." & flgPPO_Routing & ".PRV_Misc14, " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date,  " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, 'FA_1', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_id = ACS158.dbo." & flgPPO_Routing & ".PRV_Prov_id and " & _
    "(ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB') where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    '20150115 - added "where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added'"

    '20141229 - added or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB'

'spErr = ""
'20140121 - commenting out, doing this already above
'20130705 - set the license number for BCN
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set [85_country] = ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 " & _
'    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
'    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_id = ACS158.dbo." & flgPPO_Routing & ".PRV_Prov_id and " & _
'    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' " & _
'    "where ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 is not null and ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 <> '' "
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130705 - end license number

'20130507
DoEvents

'20140121 - made 85_country get updated to ACS158.dbo." & flgPPO_Routing & ".PRV_Misc14 for BCN
' 3) match on Tin, 1st init, 1st 5 of last, 1st 5 of addr (did 10 of addr)
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], ACS158.dbo." & flgPPO_Routing & ".PRV_Misc14 , " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date,  " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, 'FA_2', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_lAST_ORG],5) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_LAST_NAME, 5) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST], 1) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME, 1) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) > '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0' and " & _
    "(ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB') AND " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.service_to is null " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20141229 - added or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB'

'spErr = ""

'20140121 - doing this already above.
'20130705 - set the license number for BCN
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set [85_country] = ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 " & _
'    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
'    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
'    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_lAST_ORG],5) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_LAST_NAME, 5) AND " & _
'    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST], 1) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME, 1) AND " & _
'    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) " & _
'    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) > '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
'    "len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0' and " & _
'    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' " & _
'    "and ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 is not null and ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 <> '' "
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130705 - end license number

'20130507
DoEvents
' 4) if no first/last -> 1st 5 of addr, tin, 1st 7 of office (85 or FA office???)
'FA
'20140121 - made 85_country look at ACS158.dbo." & flgPPO_Routing & ".PRV_Misc14 for bcn
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], ACS158.dbo." & flgPPO_Routing & ".PRV_Misc14, " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date,  " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, 'FA_3', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_lAST_ORG],7) = left(ACS158.dbo." & flgPPO_Routing & ".[PRV_FAC/Off_Name], 7) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) = '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "(len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) = '0' or ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME is null) and " & _
    "(ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB') AND " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.service_to is null " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    '20141229 - added or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB'

'20130726 - added or is null - first name
'spErr = ""

'20140121 - commenting this out, doing it above.
'20130705 - set the license number for BCN
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set [85_country] = ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_lAST_ORG],7) = left(ACS158.dbo." & flgPPO_Routing & ".[PRV_FAC/Off_Name], 7) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) = '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "(len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) = '0' or ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME is null) and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' " & _
    "and ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 is not null and ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 <> '' "
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130726 - added or is null - first name
'20130705 - end license number

'20140121 - made 85_country get updated from ACS158.dbo." & flgPPO_Routing & ".PRV_Misc14
'85
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], ACS158.dbo." & flgPPO_Routing & ".PRV_Misc14, " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date,  " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, 'FA_4', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_lAST_ORG],7) = left(ACS158.dbo." & flgPPO_Routing & ".[PRV_FAC/Off_Name], 7) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) = '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "(len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) = '0' or ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME is null) and " & _
    "(ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB') AND " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.service_to is null " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20141229 - added or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB'

'20130726 - added or is null - first name
'spErr = ""

'20140121 - commenting out, doing above.
'20130705 - set the license number for BCN
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set [85_country] = ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_lAST_ORG],7) = left(ACS158.dbo." & flgPPO_Routing & ".[PRV_FAC/Off_Name], 7) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) = '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "(len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) = '0' or ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME is null)  and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' " & _
    "and ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 is not null and ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 <> '' "
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130726 - added or is null - first name
'20130705 - end license number

' 5) if name as office, then like name in office
'I believe we build that out when we do the parsing.

' 2) we'll make a key off billing (normal)
flgClientBilling = "1"
        Call CreateBLI
' 1a) match on location key - only
'20140121 - made 85_country get updated to ACS158.dbo." & flgPPO_Routing & ".PRV_Misc14 for BCN
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], ACS158.dbo." & flgPPO_Routing & ".PRV_Misc14, " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date,  " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, '85_1', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_id = ACS158.dbo." & flgPPO_Routing & ".PRV_Prov_id and " & _
    "(ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB') AND " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.service_to is null where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added'" & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    '20150115 - added "where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added'"
    '20141229 - added or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB'
'spErr = ""

'20140121 - commenting out, doing above.
'20130705 - set the license number for BCN
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set [85_country] = ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_id = ACS158.dbo." & flgPPO_Routing & ".PRV_Prov_id and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' " & _
    "where ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 is not null and ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 <> '' "
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130705 - end license number
'write a match 1 or 2 in the edi_table when we find that match

'        Call CreateBLI
        'If Len(spErr) > 0 Then GoTo SP_SQL_Error

'20140121 - updating 85_country to ACS158.dbo." & flgPPO_Routing & ".PRV_Misc14 for BCN
' 3) match on Tin, 1st init, 1st 5 of last, 1st 5 of addr (did 10 of addr)
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], ACS158.dbo." & flgPPO_Routing & ".PRV_Misc14, " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date,  " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, '85_2', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_lAST_ORG],5) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_LAST_NAME, 5) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST], 1) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME, 1) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) > '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0' and " & _
    "(ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB') AND " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.service_to is null " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20141229 - added or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB'

'spErr = ""

'20140121 - commenting out, doing above.
'20130705 - set the license number for BCN
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set [85_country] = ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_lAST_ORG],5) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_LAST_NAME, 5) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST], 1) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME, 1) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) > '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0' and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' " & _
    "and ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 is not null and ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 <> '' "
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130705 - end license number
' 4) if no first/last -> 1st 5 of addr, tin, 1st 7 of office

'20140121 - make 85_country get updated with ACS158.dbo." & flgPPO_Routing & ".PRV_Misc14 for BCN
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], ACS158.dbo." & flgPPO_Routing & ".PRV_Misc14 , " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date,  " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, '85_3', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_lAST_ORG],7) = left(ACS158.dbo." & flgPPO_Routing & ".[PRV_FAC/Off_Name], 7) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) = '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "(len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) = '0' or ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME is null)  and " & _
    "(ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB') AND " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.service_to is null " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20130726 - added is null names

    '20141229 added or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB'

'20140121 - commenting out, doing above.
'20130705 - set the license number for BCN
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set [85_country] = ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_lAST_ORG],7) = left(ACS158.dbo." & flgPPO_Routing & ".[PRV_FAC/Off_Name], 7) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) = '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "(len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) = '0' or ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME is null)  and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' " & _
    "and ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 is not null and ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 <> '' "
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20130726 -added is null first name
'20130705 - end license number
' 5) if name as office, then like name in office
End If

'20130710 - this was commented out of a section below, but if we say it's BCN, then it is.
'20130529
mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
          "set " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.original_ppo = " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130529 - end
'20130710 - end

End Function
Function ACS_External_Matching_Test_New_Match()
'20230829 - purpose of this update is to put the adds in the Inbound_EDI_Providers_BCBS_NPI_Match table
'20130624 - only if it's a dental
'20140107 - doing this regardless if for clm08
'If UCase(STRCLIENT_CODE) = "ACS158" And (Left(Right(GS_8, 5), 3) = "224" Or Left(Right(GS_8, 5), 3) = "097") And flg_CLM08 <> "Y" Then

If UCase(STRCLIENT_CODE) = "ACS158" And (Left(Right(GS_8, 5), 3) = "224" Or Left(Right(GS_8, 5), 3) = "097") Then

' 1) we'll make a key off location (thats different)
flgClientBilling = "3"
        Call CreateBLI
        'If Len(spErr) > 0 Then GoTo SP_SQL_Error
' 1a) match on location key - only
'20130624 - match steps
'20140402 - comment out update of service_from with bli_id
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set service_from = bli_id"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130624 - end

'20140121 - made 85_country get updated to "ACS158.dbo." & flgPPO_Routing & ".PRV_Misc14" for BCN
'20230406 - added max() around effective date
'20230425 - took out the max() around effective date and added it to the bottom.

'mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
'    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers "
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], ACS158.dbo." & flgPPO_Routing & ".PRV_Misc14, " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date,  " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, 'FA_1', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_id = ACS158.dbo." & flgPPO_Routing & ".PRV_Prov_id and " & _
    "(ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB') " & _
    "where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' " & _
    "and ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date in (select max(ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date) from ACS158.dbo." & flgPPO_Routing & " where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_id = ACS158.dbo." & flgPPO_Routing & ".PRV_Prov_id ) " & _
    " SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match OFF "
    '"SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

'now lets delete again...
mainQry = "delete from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_key " & _
          "in (select BLI_Key from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

    '20150115 - added "where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added'"

    '20141229 - added or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB'

'spErr = ""
'20140121 - commenting out, doing this already above
'20130705 - set the license number for BCN
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set [85_country] = ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 " & _
'    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
'    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_id = ACS158.dbo." & flgPPO_Routing & ".PRV_Prov_id and " & _
'    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' " & _
'    "where ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 is not null and ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 <> '' "
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130705 - end license number

'20130507
DoEvents

'20140121 - made 85_country get updated to ACS158.dbo." & flgPPO_Routing & ".PRV_Misc14 for BCN
' 3) match on Tin, 1st init, 1st 5 of last, 1st 5 of addr (did 10 of addr)
'20230406 - added max() around effective date
'20230425 - erroring, removing the max() around effective date and including it in the bottom.
'20230829 - insert into other table.
'mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
'    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers "
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], ACS158.dbo." & flgPPO_Routing & ".PRV_Misc14 , " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date,  " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, 'FA_2', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_lAST_ORG],5) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_LAST_NAME, 5) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST], 1) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME, 1) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) > '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0' and " & _
    "(ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB') AND " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.service_to is null " & _
    "and ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date in (select max(ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date) from ACS158.dbo." & flgPPO_Routing & " where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_id = ACS158.dbo." & flgPPO_Routing & ".PRV_Prov_id ) " & _
    " SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match OFF "
    '"SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20230829 = lets delete again
mainQry = "delete from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_key " & _
          "in (select BLI_Key from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20141229 - added or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB'

'spErr = ""

'20140121 - doing this already above.
'20130705 - set the license number for BCN
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set [85_country] = ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 " & _
'    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
'    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
'    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_lAST_ORG],5) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_LAST_NAME, 5) AND " & _
'    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST], 1) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME, 1) AND " & _
'    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) " & _
'    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) > '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
'    "len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0' and " & _
'    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' " & _
'    "and ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 is not null and ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 <> '' "
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130705 - end license number

'20130507
DoEvents
' 4) if no first/last -> 1st 5 of addr, tin, 1st 7 of office (85 or FA office???)
'FA
'20140121 - made 85_country look at ACS158.dbo." & flgPPO_Routing & ".PRV_Misc14 for bcn
'20230406 - added max() around effective date
'20230425 - removed max() added it to the bottom
'20230829 - adding to the match table:
'mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
'    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _

    mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], ACS158.dbo." & flgPPO_Routing & ".PRV_Misc14, " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date,  " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, 'FA_3', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_lAST_ORG],7) = left(ACS158.dbo." & flgPPO_Routing & ".[PRV_FAC/Off_Name], 7) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) = '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "(len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) = '0' or ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME is null) and " & _
    "(ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB') AND " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.service_to is null " & _
    "and ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date in (select max(ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date) from ACS158.dbo." & flgPPO_Routing & " where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_id = ACS158.dbo." & flgPPO_Routing & ".PRV_Prov_id ) " & _
    " SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match OFF "
        '"SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20230829 - lets delete again
mainQry = "delete from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_key " & _
          "in (select BLI_Key from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)


    '20141229 - added or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB'

'20130726 - added or is null - first name
'spErr = ""

'20140121 - commenting this out, doing it above.
'20130705 - set the license number for BCN
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set [85_country] = ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_lAST_ORG],7) = left(ACS158.dbo." & flgPPO_Routing & ".[PRV_FAC/Off_Name], 7) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) = '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "(len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) = '0' or ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME is null) and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' " & _
    "and ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 is not null and ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 <> '' "
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130726 - added or is null - first name
'20130705 - end license number

'20140121 - made 85_country get updated from ACS158.dbo." & flgPPO_Routing & ".PRV_Misc14
'85
'20230406 - added max() around effective date
'20230425 - removed max() added it to the bottom
'20230829 - lets add to a new table:
'mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
'    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers "

mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], ACS158.dbo." & flgPPO_Routing & ".PRV_Misc14, " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date,  " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, 'FA_4', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_lAST_ORG],7) = left(ACS158.dbo." & flgPPO_Routing & ".[PRV_FAC/Off_Name], 7) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) = '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "(len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) = '0' or ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME is null) and " & _
    "(ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB') AND " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.service_to is null " & _
    "and ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date in (select max(ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date) from ACS158.dbo." & flgPPO_Routing & " where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_id = ACS158.dbo." & flgPPO_Routing & ".PRV_Prov_id ) " & _
    " SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match OFF "
    '"SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20230829 - lets delete again
mainQry = "delete from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_key " & _
          "in (select BLI_Key from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20141229 - added or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB'

'20130726 - added or is null - first name
'spErr = ""

'20140121 - commenting out, doing above.
'20130705 - set the license number for BCN
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set [85_country] = ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_lAST_ORG],7) = left(ACS158.dbo." & flgPPO_Routing & ".[PRV_FAC/Off_Name], 7) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) = '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "(len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) = '0' or ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME is null)  and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' " & _
    "and ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 is not null and ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 <> '' "
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130726 - added or is null - first name
'20130705 - end license number

' 5) if name as office, then like name in office
'I believe we build that out when we do the parsing.

' 2) we'll make a key off billing (normal)
flgClientBilling = "1"
        Call CreateBLI
'20230406 - added max() around effective date
' 1a) match on location key - only
'20140121 - made 85_country get updated to ACS158.dbo." & flgPPO_Routing & ".PRV_Misc14 for BCN
'20230425 - removed max(), added it to the bottom

'20230829 - adding to the _match table
'mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
'    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " &

mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], ACS158.dbo." & flgPPO_Routing & ".PRV_Misc14, " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date,  " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, '85_1', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_id = ACS158.dbo." & flgPPO_Routing & ".PRV_Prov_id and " & _
    "(ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB') AND " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.service_to is null where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added'" & _
    "and ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date in (select max(ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date) from ACS158.dbo." & flgPPO_Routing & " where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_id = ACS158.dbo." & flgPPO_Routing & ".PRV_Prov_id ) " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match OFF"
    '20230830 - changed it "Inbound_EDI_Providers_BCBS_NPI_Match" OFF
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

mainQry = "delete from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_key " & _
          "in (select BLI_Key from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

    '20150115 - added "where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added'"
    '20141229 - added or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB'
'spErr = ""

'20140121 - commenting out, doing above.
'20130705 - set the license number for BCN
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set [85_country] = ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_id = ACS158.dbo." & flgPPO_Routing & ".PRV_Prov_id and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' " & _
    "where ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 is not null and ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 <> '' "
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130705 - end license number
'write a match 1 or 2 in the edi_table when we find that match

'        Call CreateBLI
        'If Len(spErr) > 0 Then GoTo SP_SQL_Error

'20230406 - added max() around effective date
'20140121 - updating 85_country to ACS158.dbo." & flgPPO_Routing & ".PRV_Misc14 for BCN
' 3) match on Tin, 1st init, 1st 5 of last, 1st 5 of addr (did 10 of addr)
'20230425 - removed max(), added it to the bottom

'20230829 - adding to a new table
'mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
'    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " &
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], ACS158.dbo." & flgPPO_Routing & ".PRV_Misc14, " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date,  " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, '85_2', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_lAST_ORG],5) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_LAST_NAME, 5) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST], 1) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME, 1) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) > '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0' and " & _
    "(ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB') AND " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.service_to is null " & _
    "and ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date in (select max(ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date) from ACS158.dbo." & flgPPO_Routing & " where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_id = ACS158.dbo." & flgPPO_Routing & ".PRV_Prov_id ) " & _
    " SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match OFF "
    '"SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20230829 - lets delete again
mainQry = "delete from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_key " & _
          "in (select BLI_Key from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)


'20141229 - added or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB'

'spErr = ""

'20140121 - commenting out, doing above.
'20130705 - set the license number for BCN
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set [85_country] = ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_lAST_ORG],5) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_LAST_NAME, 5) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST], 1) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME, 1) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) > '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0' and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' " & _
    "and ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 is not null and ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 <> '' "
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130705 - end license number
' 4) if no first/last -> 1st 5 of addr, tin, 1st 7 of office

'20230406 - added max() around effective date
'20140121 - make 85_country get updated with ACS158.dbo." & flgPPO_Routing & ".PRV_Misc14 for BCN
'20230425 - removed max(), added to the bottom

'20230829 - adding to a new table
'mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
'    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " &
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], ACS158.dbo." & flgPPO_Routing & ".PRV_Misc14 , " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date,  " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, '85_3', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_lAST_ORG],7) = left(ACS158.dbo." & flgPPO_Routing & ".[PRV_FAC/Off_Name], 7) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) = '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "(len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) = '0' or ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME is null)  and " & _
    "(ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB') AND " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.service_to is null " & _
    "and ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date in (select max(ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date) from ACS158.dbo." & flgPPO_Routing & " where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_id = ACS158.dbo." & flgPPO_Routing & ".PRV_Prov_id ) " & _
    " SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match OFF "
    '"SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20130726 - added is null names

'20230829 - delete again
mainQry = "delete from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_key " & _
          "in (select BLI_Key from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

    '20141229 added or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB'

'20140121 - commenting out, doing above.
'20130705 - set the license number for BCN
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set [85_country] = ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_lAST_ORG],7) = left(ACS158.dbo." & flgPPO_Routing & ".[PRV_FAC/Off_Name], 7) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) = '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "(len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) = '0' or ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME is null)  and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' " & _
    "and ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 is not null and ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 <> '' "
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20130726 -added is null first name
'20130705 - end license number
' 5) if name as office, then like name in office
End If

'20130710 - this was commented out of a section below, but if we say it's BCN, then it is.
'20130529
mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
          "set " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.original_ppo = " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130529 - end
'20130710 - end

'20230829 - we did it on inbound, lets do it on our match table too:
mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match " & _
          "set " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.original_ppo = " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.ppo_code "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20230829

End Function

Function ACS_External_Matching_Test()
'20130624 - only if it's a dental
'20140107 - doing this regardless if for clm08
'If UCase(STRCLIENT_CODE) = "ACS158" And (Left(Right(GS_8, 5), 3) = "224" Or Left(Right(GS_8, 5), 3) = "097") And flg_CLM08 <> "Y" Then

If UCase(STRCLIENT_CODE) = "ACS158" And (Left(Right(GS_8, 5), 3) = "224" Or Left(Right(GS_8, 5), 3) = "097") Then

' 1) we'll make a key off location (thats different)
flgClientBilling = "3"
        Call CreateBLI
        'If Len(spErr) > 0 Then GoTo SP_SQL_Error
' 1a) match on location key - only
'20130624 - match steps
'20140402 - comment out update of service_from with bli_id
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set service_from = bli_id"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130624 - end

'20140121 - made 85_country get updated to "ACS158.dbo." & flgPPO_Routing & ".PRV_Misc14" for BCN
'20230406 - added max() around effective date
'20230425 - took out the max() around effective date and added it to the bottom.
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], ACS158.dbo." & flgPPO_Routing & ".PRV_Misc14, " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date,  " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, 'FA_1', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_id = ACS158.dbo." & flgPPO_Routing & ".PRV_Prov_id and " & _
    "(ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB') " & _
    "where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' " & _
    "and ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date in (select max(ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date) from ACS158.dbo." & flgPPO_Routing & " where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_id = ACS158.dbo." & flgPPO_Routing & ".PRV_Prov_id ) " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    '20150115 - added "where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added'"

    '20141229 - added or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB'

'spErr = ""
'20140121 - commenting out, doing this already above
'20130705 - set the license number for BCN
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set [85_country] = ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 " & _
'    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
'    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_id = ACS158.dbo." & flgPPO_Routing & ".PRV_Prov_id and " & _
'    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' " & _
'    "where ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 is not null and ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 <> '' "
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130705 - end license number

'20130507
DoEvents

'20140121 - made 85_country get updated to ACS158.dbo." & flgPPO_Routing & ".PRV_Misc14 for BCN
' 3) match on Tin, 1st init, 1st 5 of last, 1st 5 of addr (did 10 of addr)
'20230406 - added max() around effective date
'20230425 - erroring, removing the max() around effective date and including it in the bottom.
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], ACS158.dbo." & flgPPO_Routing & ".PRV_Misc14 , " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date,  " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, 'FA_2', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_lAST_ORG],5) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_LAST_NAME, 5) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST], 1) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME, 1) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) > '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0' and " & _
    "(ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB') AND " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.service_to is null " & _
    "and ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date in (select max(ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date) from ACS158.dbo." & flgPPO_Routing & " where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_id = ACS158.dbo." & flgPPO_Routing & ".PRV_Prov_id ) " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20141229 - added or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB'

'spErr = ""

'20140121 - doing this already above.
'20130705 - set the license number for BCN
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set [85_country] = ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 " & _
'    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
'    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
'    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_lAST_ORG],5) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_LAST_NAME, 5) AND " & _
'    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST], 1) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME, 1) AND " & _
'    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) " & _
'    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) > '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
'    "len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0' and " & _
'    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' " & _
'    "and ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 is not null and ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 <> '' "
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130705 - end license number

'20130507
DoEvents
' 4) if no first/last -> 1st 5 of addr, tin, 1st 7 of office (85 or FA office???)
'FA
'20140121 - made 85_country look at ACS158.dbo." & flgPPO_Routing & ".PRV_Misc14 for bcn
'20230406 - added max() around effective date
'20230425 - removed max() added it to the bottom
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], ACS158.dbo." & flgPPO_Routing & ".PRV_Misc14, " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date,  " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, 'FA_3', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_lAST_ORG],7) = left(ACS158.dbo." & flgPPO_Routing & ".[PRV_FAC/Off_Name], 7) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) = '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "(len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) = '0' or ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME is null) and " & _
    "(ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB') AND " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.service_to is null " & _
    "and ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date in (select max(ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date) from ACS158.dbo." & flgPPO_Routing & " where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_id = ACS158.dbo." & flgPPO_Routing & ".PRV_Prov_id ) " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    '20141229 - added or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB'

'20130726 - added or is null - first name
'spErr = ""

'20140121 - commenting this out, doing it above.
'20130705 - set the license number for BCN
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set [85_country] = ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_lAST_ORG],7) = left(ACS158.dbo." & flgPPO_Routing & ".[PRV_FAC/Off_Name], 7) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) = '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "(len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) = '0' or ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME is null) and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' " & _
    "and ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 is not null and ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 <> '' "
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130726 - added or is null - first name
'20130705 - end license number

'20140121 - made 85_country get updated from ACS158.dbo." & flgPPO_Routing & ".PRV_Misc14
'85
'20230406 - added max() around effective date
'20230425 - removed max() added it to the bottom
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], ACS158.dbo." & flgPPO_Routing & ".PRV_Misc14, " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date,  " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, 'FA_4', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_lAST_ORG],7) = left(ACS158.dbo." & flgPPO_Routing & ".[PRV_FAC/Off_Name], 7) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) = '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "(len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) = '0' or ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME is null) and " & _
    "(ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB') AND " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.service_to is null " & _
    "and ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date in (select max(ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date) from ACS158.dbo." & flgPPO_Routing & " where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_id = ACS158.dbo." & flgPPO_Routing & ".PRV_Prov_id ) " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20141229 - added or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB'

'20130726 - added or is null - first name
'spErr = ""

'20140121 - commenting out, doing above.
'20130705 - set the license number for BCN
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set [85_country] = ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_lAST_ORG],7) = left(ACS158.dbo." & flgPPO_Routing & ".[PRV_FAC/Off_Name], 7) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) = '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "(len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) = '0' or ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME is null)  and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' " & _
    "and ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 is not null and ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 <> '' "
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130726 - added or is null - first name
'20130705 - end license number

' 5) if name as office, then like name in office
'I believe we build that out when we do the parsing.

' 2) we'll make a key off billing (normal)
flgClientBilling = "1"
        Call CreateBLI
'20230406 - added max() around effective date
' 1a) match on location key - only
'20140121 - made 85_country get updated to ACS158.dbo." & flgPPO_Routing & ".PRV_Misc14 for BCN
'20230425 - removed max(), added it to the bottom
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], ACS158.dbo." & flgPPO_Routing & ".PRV_Misc14, " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date,  " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, '85_1', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_id = ACS158.dbo." & flgPPO_Routing & ".PRV_Prov_id and " & _
    "(ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB') AND " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.service_to is null where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added'" & _
    "and ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date in (select max(ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date) from ACS158.dbo." & flgPPO_Routing & " where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_id = ACS158.dbo." & flgPPO_Routing & ".PRV_Prov_id ) " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    '20150115 - added "where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added'"
    '20141229 - added or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB'
'spErr = ""

'20140121 - commenting out, doing above.
'20130705 - set the license number for BCN
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set [85_country] = ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_id = ACS158.dbo." & flgPPO_Routing & ".PRV_Prov_id and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' " & _
    "where ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 is not null and ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 <> '' "
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130705 - end license number
'write a match 1 or 2 in the edi_table when we find that match

'        Call CreateBLI
        'If Len(spErr) > 0 Then GoTo SP_SQL_Error

'20230406 - added max() around effective date
'20140121 - updating 85_country to ACS158.dbo." & flgPPO_Routing & ".PRV_Misc14 for BCN
' 3) match on Tin, 1st init, 1st 5 of last, 1st 5 of addr (did 10 of addr)
'20230425 - removed max(), added it to the bottom
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], ACS158.dbo." & flgPPO_Routing & ".PRV_Misc14, " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date,  " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, '85_2', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_lAST_ORG],5) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_LAST_NAME, 5) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST], 1) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME, 1) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) > '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0' and " & _
    "(ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB') AND " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.service_to is null " & _
    "and ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date in (select max(ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date) from ACS158.dbo." & flgPPO_Routing & " where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_id = ACS158.dbo." & flgPPO_Routing & ".PRV_Prov_id ) " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20141229 - added or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB'

'spErr = ""

'20140121 - commenting out, doing above.
'20130705 - set the license number for BCN
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set [85_country] = ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_lAST_ORG],5) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_LAST_NAME, 5) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST], 1) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME, 1) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) > '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0' and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' " & _
    "and ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 is not null and ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 <> '' "
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130705 - end license number
' 4) if no first/last -> 1st 5 of addr, tin, 1st 7 of office

'20230406 - added max() around effective date
'20140121 - make 85_country get updated with ACS158.dbo." & flgPPO_Routing & ".PRV_Misc14 for BCN
'20230425 - removed max(), added to the bottom
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], ACS158.dbo." & flgPPO_Routing & ".PRV_Misc14 , " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date,  " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, '85_3', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_lAST_ORG],7) = left(ACS158.dbo." & flgPPO_Routing & ".[PRV_FAC/Off_Name], 7) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) = '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "(len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) = '0' or ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME is null)  and " & _
    "(ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB') AND " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.service_to is null " & _
    "and ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date in (select max(ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date) from ACS158.dbo." & flgPPO_Routing & " where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_id = ACS158.dbo." & flgPPO_Routing & ".PRV_Prov_id ) " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20130726 - added is null names

    '20141229 added or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB'

'20140121 - commenting out, doing above.
'20130705 - set the license number for BCN
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set [85_country] = ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_lAST_ORG],7) = left(ACS158.dbo." & flgPPO_Routing & ".[PRV_FAC/Off_Name], 7) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) = '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "(len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) = '0' or ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME is null)  and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' " & _
    "and ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 is not null and ACS158.dbo." & flgPPO_Routing & ".PRV_MISC14 <> '' "
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20130726 -added is null first name
'20130705 - end license number
' 5) if name as office, then like name in office
End If

'20130710 - this was commented out of a section below, but if we say it's BCN, then it is.
'20130529
mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
          "set " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.original_ppo = " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130529 - end
'20130710 - end

End Function



Function ACS_External_NPI_BCN_Test_pre_20230416()
'updated 20140305 - to include TIN and NPI.

If UCase(STRCLIENT_CODE) = "ACS158" And (Left(Right(GS_8, 5), 3) = "224" Or Left(Right(GS_8, 5), 3) = "097") Then


Dim rsGetMaxEff As New ADODB.Recordset
Dim rsGetFee As New ADODB.Recordset
'Dim rsSelectInProv As New ADODB.Recordset

'danny
'rsGetMaxEff.Open "SELECT PRV_TIN, PRV_PPO, MAX(PRV_Eff_Date) AS Max_Eff_Date, PRV_Trm_Date " & _
                  "From ACS158.dbo." & flgPPO_Routing & " WHERE (PRV_Trm_Date IS NULL OR " & _
                  "PRV_Trm_Date = '' OR PRV_Trm_Date = ' ') GROUP BY PRV_TIN, PRV_PPO, PRV_Trm_Date " & _
                  "HAVING (PRV_PPO = 'BCN') ORDER BY PRV_TIN, Max_Eff_Date", shConn, adOpenDynamic, adLockOptimistic

'20140905 - added to only get the BCN
' "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' and "
'removed:
'HAVING (PRV_PPO = 'BCN') - goes in front of order by

'dave - modded danny to only get the tins from the table we have in " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers
rsGetMaxEff.Open "SELECT PRV_TIN, PRV_NPI, PRV_PPO, MAX(PRV_Eff_Date) AS Max_Eff_Date, PRV_Trm_Date, PRV_Misc14 " & _
                  "From ACS158.dbo." & flgPPO_Routing & " inner join " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers on " & _
                  "ACS158.dbo." & flgPPO_Routing & ".PRV_TIN = " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] AND " & _
                  "ACS158.dbo.ACS_External_Provider_Lookup.prv_NPI = " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI] where " & _
                  "(ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB') and " & _
                  "(exists(select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI] from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers)) " & _
                  "and (PRV_Trm_Date IS NULL OR " & _
                  "PRV_Trm_Date = '' OR PRV_Trm_Date = ' ') GROUP BY PRV_TIN, PRV_NPI, PRV_PPO, PRV_Trm_Date, prv_Misc14 " & _
                  "ORDER BY PRV_TIN, PRV_NPI, Max_Eff_Date", shConn, adOpenDynamic, adLockOptimistic

'20141229 added or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB'
'20130507
DoEvents
Do Until rsGetMaxEff.EOF = True
    If rsGetFee.State = 1 Then rsGetFee.Close
    rsGetFee.Open "SELECT PRV_Fee_Sched From ACS158.dbo." & flgPPO_Routing & " " & _
                  "WHERE ([PRV_NPI] = '" & rsGetMaxEff!PRV_NPI & "') " & _
                  "AND (PRV_PPO = '" & rsGetMaxEff!PRV_PPO & "') " & _
                  "AND ([PRV_TIN] = '" & rsGetMaxEff!PRV_TIN & "') " & _
                  "AND (PRV_Eff_Date = '" & rsGetMaxEff!Max_Eff_Date & "')", shConn, adOpenDynamic, adLockOptimistic

'20130507
DoEvents

'On Error Resume Next

    shConn.Execute "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
                   "INSERT INTO " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
                   "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], " & _
                   "[85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], [82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, " & _
                   "UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, " & _
                   "FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                   "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, " & _
                   "ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_Code, In_File, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, " & _
                   "HCP01, Service_From, Service_To, Original_PPO, RefEI, RefSY, NPI, Ref_Count, RefF8, PPO_Plan, pricing, panel, sched, dtype, drate, contract, " & _
                   "contract2, contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, " & _
                   "NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent) " & _
                   "SELECT Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, " & _
                   "Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], " & _
                   "[85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], '" & rsGetMaxEff!PRV_Misc14 & "', BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                   "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, '" & Left(rsGetFee!PRV_Fee_Sched, 4) & "', " & _
                   "'" & rsGetMaxEff!Max_Eff_Date & "', '" & rsGetMaxEff!PRV_Trm_Date & "', '" & rsGetMaxEff!PRV_PPO & "', FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, 'Added', Pos, " & _
                   "ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, ZP4_Errors, BLI_Key, " & _
                   "ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, " & _
                   "Client_Code, In_File, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, " & _
                   "Original_PPO, RefEI, RefSY, NPI, Ref_Count, RefF8, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, contract_style, Release_Flag, " & _
                   "Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, NM187, HCP04, Pay_To, NM185_Pos, " & _
                   "[82_NPI] , [85_NPI], LMX_Tax_Type, Office_Sent " & _
                   "FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers AS inbound_EDI_Providers_1 WHERE ([82_NPI] = '" & rsGetMaxEff!PRV_NPI & "') and ([85_SSN_TIN] = '" & rsGetMaxEff!PRV_TIN & "')" & _
                   "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"

'On Error GoTo 0
'20130507
DoEvents

    rsGetMaxEff.MoveNext
Loop

rsGetMaxEff.Close
spErr = ""
End If

End Function
Function ACS_External_NPI_BCN_Test_New_Match()
'updated 20140305 - to include TIN and NPI.

If UCase(STRCLIENT_CODE) = "ACS158" And (Left(Right(GS_8, 5), 3) = "224" Or Left(Right(GS_8, 5), 3) = "097") Then


Dim rsGetMaxEff As New ADODB.Recordset
Dim rsGetFee As New ADODB.Recordset
'Dim rsSelectInProv As New ADODB.Recordset

'danny
'rsGetMaxEff.Open "SELECT PRV_TIN, PRV_PPO, MAX(PRV_Eff_Date) AS Max_Eff_Date, PRV_Trm_Date " & _
                  "From ACS158.dbo." & flgPPO_Routing & " WHERE (PRV_Trm_Date IS NULL OR " & _
                  "PRV_Trm_Date = '' OR PRV_Trm_Date = ' ') GROUP BY PRV_TIN, PRV_PPO, PRV_Trm_Date " & _
                  "HAVING (PRV_PPO = 'BCN') ORDER BY PRV_TIN, Max_Eff_Date", shConn, adOpenDynamic, adLockOptimistic

'20140905 - added to only get the BCN
' "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' and "
'removed:
'HAVING (PRV_PPO = 'BCN') - goes in front of order by

'dave - modded danny to only get the tins from the table we have in " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers
'20230425 - added "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added'" into the selection below.
rsGetMaxEff.Open "SELECT PRV_TIN, PRV_NPI, PRV_PPO, MAX(PRV_Eff_Date) AS Max_Eff_Date, PRV_Trm_Date, PRV_Misc14 " & _
                  "From ACS158.dbo." & flgPPO_Routing & " inner join " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers on " & _
                  "ACS158.dbo." & flgPPO_Routing & ".PRV_TIN = " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] AND " & _
                  "ACS158.dbo.ACS_External_Provider_Lookup.prv_NPI = " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI] where " & _
                  "(ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB') and " & _
                  " " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
                  "(exists(select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI] from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers)) " & _
                  "and (PRV_Trm_Date IS NULL OR " & _
                  "PRV_Trm_Date = '' OR PRV_Trm_Date = ' ') GROUP BY PRV_TIN, PRV_NPI, PRV_PPO, PRV_Trm_Date, prv_Misc14 " & _
                  "ORDER BY PRV_TIN, PRV_NPI, Max_Eff_Date", shConn, adOpenDynamic, adLockOptimistic

'20141229 added or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB'
'20130507
DoEvents
Do Until rsGetMaxEff.EOF = True
    If rsGetFee.State = 1 Then rsGetFee.Close
    rsGetFee.Open "SELECT PRV_Fee_Sched From ACS158.dbo." & flgPPO_Routing & " " & _
                  "WHERE ([PRV_NPI] = '" & rsGetMaxEff!PRV_NPI & "') " & _
                  "AND (PRV_PPO = '" & rsGetMaxEff!PRV_PPO & "') " & _
                  "AND ([PRV_TIN] = '" & rsGetMaxEff!PRV_TIN & "') " & _
                  "AND (PRV_Eff_Date = '" & rsGetMaxEff!Max_Eff_Date & "')", shConn, adOpenDynamic, adLockOptimistic

'20130507
DoEvents

'On Error Resume Next

'20230829 -  we are going to insert into our new table.

    'shConn.Execute "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
    '               "INSERT INTO " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers "
    mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match " & _
                   "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], " & _
                   "[85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], [82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, " & _
                   "UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, " & _
                   "FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                   "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, " & _
                   "ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_Code, In_File, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, " & _
                   "HCP01, Service_From, Service_To, Original_PPO, RefEI, RefSY, NPI, Ref_Count, RefF8, PPO_Plan, pricing, panel, sched, dtype, drate, contract, " & _
                   "contract2, contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, " & _
                   "NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent) " & _
                   "SELECT Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, " & _
                   "Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], " & _
                   "[85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], '" & rsGetMaxEff!PRV_Misc14 & "', BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                   "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, '" & Left(rsGetFee!PRV_Fee_Sched, 4) & "', " & _
                   "'" & rsGetMaxEff!Max_Eff_Date & "', '" & rsGetMaxEff!PRV_Trm_Date & "', '" & rsGetMaxEff!PRV_PPO & "', FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, 'Added', Pos, " & _
                   "ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, ZP4_Errors, BLI_Key, " & _
                   "ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, " & _
                   "Client_Code, In_File, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, " & _
                   "Original_PPO, RefEI, RefSY, NPI, Ref_Count, RefF8, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, contract_style, Release_Flag, " & _
                   "Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, NM187, HCP04, Pay_To, NM185_Pos, " & _
                   "[82_NPI] , [85_NPI], LMX_Tax_Type, Office_Sent " & _
                   "FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers AS inbound_EDI_Providers_1 WHERE ([82_NPI] = '" & rsGetMaxEff!PRV_NPI & "') and ([85_SSN_TIN] = '" & rsGetMaxEff!PRV_TIN & "') and ([FA_Country] <> 'Added' )" & _
                   " SET IDENTITY_INSERT Inbound_EDI_Providers_BCBS_NPI_Match OFF "
                   '"SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"

'On Error GoTo 0
'20130507
DoEvents

    rsGetMaxEff.MoveNext
Loop

rsGetMaxEff.Close
spErr = ""
End If

'20230829 - lets delete again
mainQry = "delete from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_key " & _
          "in (select BLI_Key from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
End Function
Function ACS_External_NPI_BCN_Test_New_Match_Returned_to_Inbound()

If UCase(STRCLIENT_CODE) = "ACS158" And (Left(Right(GS_8, 5), 3) = "224" Or Left(Right(GS_8, 5), 3) = "097") Then
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) "
    
    mainQry = mainQry + " select " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match_BCBS_NPI_Match.Sub_Type, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match_BCBS_NPI_Match.Sub_Name, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match_BCBS_NPI_Match.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match_BCBS_NPI_Match.Sub_ID_Code,  " & _
    "" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match_BCBS_NPI_Match.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match_BCBS_NPI_Match.Sub_Type40, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match_BCBS_NPI_Match.Sub_Name40, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match_BCBS_NPI_Match.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match_BCBS_NPI_Match.Sub_ID_Code40,  " & _
    "" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match_BCBS_NPI_Match.Tel_Number, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match_BCBS_NPI_Match.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.[85_Type], " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.[85_Last_org], " & _
    "" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.[85_First], " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.[85_Middle], " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.[85_Prefix], " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.[85_Suffix], " & _
    "" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.[85_Addr1], " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.[85_Addr2], " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.[85_City], " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.[85_State], " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.[85_Zip], ACS158.dbo." & flgPPO_Routing & ".PRV_Misc14, " & _
    "" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.BLI_ID, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.Claim_Num, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.[82_Type], " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.[82_Last_org], " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.[82_First], " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.[82_Middle], " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.[82_Prefix], " & _
    "" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.[82_Suffix], " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.PRV_Degree, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.Spec_Code, " & _
    "" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.Medicare_Number, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date,  " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.FA_Type, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.FA_Addr1, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.FA_Addr2, " & _
    "" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.FA_City, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.FA_State, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.Pos, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.ZP4_City, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.ZP4_State, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.ZP4_Zip, " & _
    "" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.BLI_Key, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.ZP4_City_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.Client_code, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.In_file, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.Net_Pay, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.Discount, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.HCP13Segment, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.CheckExternal, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.Err_type,  " & _
    "" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.Err_resolution, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.BLI_last_org, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.HCP01, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.Service_From, 'FA_1', " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.Original_PPO, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.RefF8, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.RefEI, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.NPI, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.PPO_Plan, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.pricing, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.panel, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.sched, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.dtype, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.drate, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.contract, " & _
    "" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.contract2, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.contract_style, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.Release_Flag, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.Lookup_Result, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.PPO_Sent, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.Match_Date, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.Match_File, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.Match_Net, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.NetChoice, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.Srule, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.COB, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.No_Loc , " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.Ref_Count, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.NM187, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.HCP04, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.Pay_To, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.NM185_Pos, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.[82_NPI], " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.bli_id = ACS158.dbo." & flgPPO_Routing & ".PRV_Prov_id and " & _
    "(ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB') " & _
    "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.[FA_Country] <> 'Added' " & _
    "and ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date in (select max(ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date) from ACS158.dbo." & flgPPO_Routing & " where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.bli_id = ACS158.dbo." & flgPPO_Routing & ".PRV_Prov_id ) " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
 "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
 "([Sub_Entity_Code],[Sub_Type],[Sub_Name] ,[Sub_ID_Code_Qual],[Sub_ID_Code] ,[Sub_Entity_Code40] ,[Sub_Type40] ,[Sub_Name40] ,[Sub_ID_Code_Qual40] " & _
 ",[Sub_ID_Code40] ,[Tel_Number] ,[Fax_Number] ,[85_Entity_ID_Code] ,[85_Type] ,[85_Last_org] ,[85_First] ,[85_Middle] ,[85_Prefix] ,[85_Suffix] " & _
 ",[85_ID_Code_Qual] ,[85_SSN_TIN] ,[85_Addr1] ,[85_Addr2] ,[85_City] ,[85_State] ,[85_Zip] ,[85_Country] ,[BLI_ID] ,[Claim_Num] ,[82_Entity_ID_Code] " & _
 ",[82_Type] ,[82_Last_org] ,[82_First] ,[82_Middle] ,[82_Prefix] ,[82_Suffix] ,[PRV_Degree] ,[Spec_Code] ,[Medicare_Number] ,[Medicaid_Number] " & _
 ",[UPIN_Number] ,[Effective_Date] ,[Termination_Date] ,[PPO_Code] ,[FA_Entity_ID_Code] ,[FA_Type] ,[FA_Last_Org] ,[FA_Addr1] ,[FA_Addr2] ,[FA_City] " & _
 ",[FA_State] ,[FA_Zip] ,[FA_Country] ,[Pos] ,[ZP4_Addr1] ,[ZP4_City] ,[ZP4_State] ,[ZP4_Zip] ,[ZP4_Zip4] ,[ZP4_County] ,[ZP4_leftovers] ,[ZP4_DPVConfirm] " & _
 ",[ZP4_Addr2] ,[ZP4_Errors] ,[ZP4_Addr1_FA] ,[ZP4_City_FA] ,[ZP4_State_FA] ,[ZP4_Zip_FA] ,[ZP4_Zip4_FA] ,[ZP4_County_FA] ,[ZP4_leftovers_FA] " & _
 ",[ZP4_DPVConfirm_FA] ,[ZP4_Errors_FA] ,[Client_Code] ,[In_File] ,[Net_Pay] ,[Discount] ,[HCP13Segment] ,[CheckExternal] ,[Err_type] " & _
 ",[Err_resolution] ,[BLI_last_org] ,[HCP01] ,[Service_From] ,[Service_To] ,[Original_PPO] ,[RefEI] ,[RefSY] ,[NPI] ,[Ref_Count] ,[RefF8] " & _
 ",[PPO_Plan] ,[pricing] ,[panel] ,[sched] ,[dtype] ,[drate],[contract],[contract2] ,[contract_style],[Release_Flag] ,[Lookup_Result] ,[PPO_Sent] " & _
 ",[Match_Date],[Match_File],[Match_Net],[Match_PRV],[NetChoice],[Srule],[COB] ,[No_Loc] ,[NM187] " & _
 ",[HCP04] ,[Pay_To] ,[NM185_Pos] ,[82_NPI],[85_NPI],[LMX_Tax_Type] ,[Office_Sent] ,[REF_D9]) "

mainQry = mainQry + " select [Sub_Entity_Code],[Sub_Type],[Sub_Name] ,[Sub_ID_Code_Qual],[Sub_ID_Code] ,[Sub_Entity_Code40] ,[Sub_Type40] ,[Sub_Name40] ,[Sub_ID_Code_Qual40] " & _
 ",[Sub_ID_Code40] ,[Tel_Number] ,[Fax_Number] ,[85_Entity_ID_Code] ,[85_Type] ,[85_Last_org] ,[85_First] ,[85_Middle] ,[85_Prefix] ,[85_Suffix] " & _
 ",[85_ID_Code_Qual] ,[85_SSN_TIN] ,[85_Addr1] ,[85_Addr2] ,[85_City] ,[85_State] ,[85_Zip] ,[85_Country] ,[BLI_ID] ,[Claim_Num] ,[82_Entity_ID_Code] " & _
 ",[82_Type] ,[82_Last_org] ,[82_First] ,[82_Middle] ,[82_Prefix] ,[82_Suffix] ,[PRV_Degree] ,[Spec_Code] ,[Medicare_Number] ,[Medicaid_Number] " & _
 ",[UPIN_Number] ,[Effective_Date] ,[Termination_Date] ,[PPO_Code] ,[FA_Entity_ID_Code] ,[FA_Type] ,[FA_Last_Org] ,[FA_Addr1] ,[FA_Addr2] ,[FA_City] " & _
 ",[FA_State] ,[FA_Zip] ,[FA_Country] ,[Pos] ,[ZP4_Addr1] ,[ZP4_City] ,[ZP4_State] ,[ZP4_Zip] ,[ZP4_Zip4] ,[ZP4_County] ,[ZP4_leftovers] ,[ZP4_DPVConfirm] " & _
 ",[ZP4_Addr2] ,[ZP4_Errors] ,[ZP4_Addr1_FA] ,[ZP4_City_FA] ,[ZP4_State_FA] ,[ZP4_Zip_FA] ,[ZP4_Zip4_FA] ,[ZP4_County_FA] ,[ZP4_leftovers_FA] " & _
 ",[ZP4_DPVConfirm_FA] ,[ZP4_Errors_FA] ,[Client_Code] ,[In_File] ,[Net_Pay] ,[Discount] ,[HCP13Segment] ,[CheckExternal] ,[Err_type] " & _
 ",[Err_resolution] ,[BLI_last_org] ,[HCP01] ,[Service_From] ,[Service_To] ,[Original_PPO] ,[RefEI] ,[RefSY] ,[NPI] ,[Ref_Count] ,[RefF8] " & _
 ",[PPO_Plan] ,[pricing] ,[panel] ,[sched] ,[dtype] ,[drate],[contract],[contract2] ,[contract_style],[Release_Flag] ,[Lookup_Result] ,[PPO_Sent] " & _
 ",[Match_Date],[Match_File],[Match_Net],[Match_PRV],[NetChoice],[Srule],[COB] ,[No_Loc] ,[NM187] " & _
 ",[HCP04] ,[Pay_To] ,[NM185_Pos] ,[82_NPI],[85_NPI],[LMX_Tax_Type] ,[Office_Sent] ,[REF_D9]) " & _
 "from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match " & _
 "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"

x = ExecuteSQL2(mainQry, spErr, sqlRow)


'now lets delete again...but from the Inbound_EDI_Providers_BCBS_NPI_Match
mainQry = "delete from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match.bli_key " & _
          "in (select BLI_Key from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers) "
'mainQry = "delete from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_key " & _
          "in (select BLI_Key from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_BCBS_NPI_Match) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If

End Function
Function ACS_External_NPI_BCN_Test()
'updated 20140305 - to include TIN and NPI.

If UCase(STRCLIENT_CODE) = "ACS158" And (Left(Right(GS_8, 5), 3) = "224" Or Left(Right(GS_8, 5), 3) = "097") Then


Dim rsGetMaxEff As New ADODB.Recordset
Dim rsGetFee As New ADODB.Recordset
'Dim rsSelectInProv As New ADODB.Recordset

'danny
'rsGetMaxEff.Open "SELECT PRV_TIN, PRV_PPO, MAX(PRV_Eff_Date) AS Max_Eff_Date, PRV_Trm_Date " & _
                  "From ACS158.dbo." & flgPPO_Routing & " WHERE (PRV_Trm_Date IS NULL OR " & _
                  "PRV_Trm_Date = '' OR PRV_Trm_Date = ' ') GROUP BY PRV_TIN, PRV_PPO, PRV_Trm_Date " & _
                  "HAVING (PRV_PPO = 'BCN') ORDER BY PRV_TIN, Max_Eff_Date", shConn, adOpenDynamic, adLockOptimistic

'20140905 - added to only get the BCN
' "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' and "
'removed:
'HAVING (PRV_PPO = 'BCN') - goes in front of order by

'dave - modded danny to only get the tins from the table we have in " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers
'20230425 - added "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added'" into the selection below.
rsGetMaxEff.Open "SELECT PRV_TIN, PRV_NPI, PRV_PPO, MAX(PRV_Eff_Date) AS Max_Eff_Date, PRV_Trm_Date, PRV_Misc14 " & _
                  "From ACS158.dbo." & flgPPO_Routing & " inner join " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers on " & _
                  "ACS158.dbo." & flgPPO_Routing & ".PRV_TIN = " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] AND " & _
                  "ACS158.dbo.ACS_External_Provider_Lookup.prv_NPI = " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI] where " & _
                  "(ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN' or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB') and " & _
                  " " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
                  "(exists(select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI] from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers)) " & _
                  "and (PRV_Trm_Date IS NULL OR " & _
                  "PRV_Trm_Date = '' OR PRV_Trm_Date = ' ') GROUP BY PRV_TIN, PRV_NPI, PRV_PPO, PRV_Trm_Date, prv_Misc14 " & _
                  "ORDER BY PRV_TIN, PRV_NPI, Max_Eff_Date", shConn, adOpenDynamic, adLockOptimistic

'20141229 added or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCB'
'20130507
DoEvents
Do Until rsGetMaxEff.EOF = True
    If rsGetFee.State = 1 Then rsGetFee.Close
    rsGetFee.Open "SELECT PRV_Fee_Sched From ACS158.dbo." & flgPPO_Routing & " " & _
                  "WHERE ([PRV_NPI] = '" & rsGetMaxEff!PRV_NPI & "') " & _
                  "AND (PRV_PPO = '" & rsGetMaxEff!PRV_PPO & "') " & _
                  "AND ([PRV_TIN] = '" & rsGetMaxEff!PRV_TIN & "') " & _
                  "AND (PRV_Eff_Date = '" & rsGetMaxEff!Max_Eff_Date & "')", shConn, adOpenDynamic, adLockOptimistic

'20130507
DoEvents

'On Error Resume Next

    shConn.Execute "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
                   "INSERT INTO " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
                   "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], " & _
                   "[85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], [82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, " & _
                   "UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, " & _
                   "FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                   "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, " & _
                   "ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_Code, In_File, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, " & _
                   "HCP01, Service_From, Service_To, Original_PPO, RefEI, RefSY, NPI, Ref_Count, RefF8, PPO_Plan, pricing, panel, sched, dtype, drate, contract, " & _
                   "contract2, contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, " & _
                   "NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent) " & _
                   "SELECT Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, " & _
                   "Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], " & _
                   "[85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], '" & rsGetMaxEff!PRV_Misc14 & "', BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                   "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, '" & Left(rsGetFee!PRV_Fee_Sched, 4) & "', " & _
                   "'" & rsGetMaxEff!Max_Eff_Date & "', '" & rsGetMaxEff!PRV_Trm_Date & "', '" & rsGetMaxEff!PRV_PPO & "', FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, 'Added', Pos, " & _
                   "ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, ZP4_Errors, BLI_Key, " & _
                   "ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, " & _
                   "Client_Code, In_File, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, " & _
                   "Original_PPO, RefEI, RefSY, NPI, Ref_Count, RefF8, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, contract_style, Release_Flag, " & _
                   "Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, NM187, HCP04, Pay_To, NM185_Pos, " & _
                   "[82_NPI] , [85_NPI], LMX_Tax_Type, Office_Sent " & _
                   "FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers AS inbound_EDI_Providers_1 WHERE ([82_NPI] = '" & rsGetMaxEff!PRV_NPI & "') and ([85_SSN_TIN] = '" & rsGetMaxEff!PRV_TIN & "') and ([FA_Country] <> 'Added' )" & _
                   "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"

'On Error GoTo 0
'20130507
DoEvents

    rsGetMaxEff.MoveNext
Loop

rsGetMaxEff.Close
spErr = ""
End If

End Function



Function ACS_External_Matching_MAR_MEA()
'20130705 - only if it's NOT a dental
If STRCLIENT_CODE = "ACS158" And (Left(Right(GS_8, 5), 3) <> "224" And Left(Right(GS_8, 5), 3) <> "097") Then

'20131004 - update to MED, change it back at the end
mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set PPO_Code = 'MED' where ppo_code = '561629757' "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20131004 - end

' 1) we'll make a key off location (thats different)
flgClientBilling = "3"
        Call CreateBLI
        'If Len(spErr) > 0 Then GoTo SP_SQL_Error
' 1a) match on location key - only
'20130624 - match steps
'20140402 - comment out set service_from with bli_id
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set service_from = bli_id"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130624 - end
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Country], " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date,  " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, 'FA_1', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_id = ACS158.dbo." & flgPPO_Routing & ".PRV_Prov_id and " & _
    "(ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'MEA' or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'MAR')" & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    'Stop

    '20131004
mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code = ACS158.dbo." & flgPPO_Routing & ".PRV_spec1 " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_id = ACS158.dbo." & flgPPO_Routing & ".PRV_Prov_id and " & _
    "(ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'MEA' or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'MAR') " & _
    "where (" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code = '' or " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code is null) and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Country = 'Added' "

x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20131004
'Stop
'spErr = ""
'20130507
DoEvents

' 3) match on Tin, 1st init, 1st 5 of last, 1st 5 of addr (did 10 of addr)
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Country], " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date,  " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, 'FA_2', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_lAST_ORG],5) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_LAST_NAME, 5) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST], 1) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME, 1) AND " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_County_FA] = ACS158.dbo." & flgPPO_Routing & ".PRV_County " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) > '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "(len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0' )  and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'MEA' and " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_County_FA] = 'ALAMANCE' " & _
    "AND " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.service_to is null " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

'spErr = ""
'Stop

    '20131004
mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code = ACS158.dbo." & flgPPO_Routing & ".PRV_spec1 " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_lAST_ORG],5) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_LAST_NAME, 5) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST], 1) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME, 1) AND " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_County_FA] = ACS158.dbo." & flgPPO_Routing & ".PRV_County " & _
    "where (" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code = '' or " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code is null) and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Country = 'Added' " & _
    "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Code = 'MEA' " & _
    "and len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) > '0'"
x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20131004
'Stop

mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Country], " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date,  " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, 'FA_2', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_lAST_ORG],5) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_LAST_NAME, 5) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST], 1) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME, 1) AND " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_County_FA] = ACS158.dbo." & flgPPO_Routing & ".PRV_County " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) > '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "(len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0')  and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'MAR' and " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_County_FA] in ('ALAMANCE', 'ROCKINGHAM', 'GUILFORD') " & _
    "AND " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.service_to is null " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130726 - added is null first name
'spErr = ""
'Stop
    '20131004
mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code = ACS158.dbo." & flgPPO_Routing & ".PRV_spec1 " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_lAST_ORG],5) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_LAST_NAME, 5) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST], 1) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME, 1) AND " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_County_FA] = ACS158.dbo." & flgPPO_Routing & ".PRV_County " & _
    "where (" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code = '' or " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code is null) and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Country = 'Added' " & _
    "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Code = 'MAR' " & _
    "and len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) > '0'"
x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20131004
'Stop

'20130507
DoEvents
' 4) if no first/last -> 1st 5 of addr, tin, 1st 7 of office (85 or FA office???)
'FA
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Country], " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date,  " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, 'FA_3', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_lAST_ORG],10) = left(ACS158.dbo." & flgPPO_Routing & ".[PRV_FAC/Off_Name], 10) AND " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_County_FA] = ACS158.dbo." & flgPPO_Routing & ".PRV_County " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) = '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "(len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) = '0' or ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME is null)  and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'MEA' and " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_County_FA] = 'ALAMANCE' " & _
    "AND " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.service_to is null " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'201307296 - added is null first name
'spErr = ""
'Stop

    '20131004
mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code = ACS158.dbo." & flgPPO_Routing & ".PRV_spec1 " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_lAST_ORG],10) = left(ACS158.dbo." & flgPPO_Routing & ".[PRV_FAC/Off_Name], 10) AND " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_County_FA] = ACS158.dbo." & flgPPO_Routing & ".PRV_County " & _
    "where (" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code = '' or " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code is null) and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Country = 'Added' " & _
    "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Code = 'MEA' " & _
    "and len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) = '0'"
x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20131004
'Stop

mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Country], " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date,  " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, 'FA_3', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_lAST_ORG],10) = left(ACS158.dbo." & flgPPO_Routing & ".[PRV_FAC/Off_Name], 10) AND " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_County_FA] = ACS158.dbo." & flgPPO_Routing & ".PRV_County " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) = '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "(len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) = '0' or ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME is null)  and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'MAR' and " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_County_FA] in ('ALAMANCE', 'ROCKINGHAM', 'GUILFORD') " & _
    "AND " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.service_to is null " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130726 - added is null to first name
'spErr = ""
'Stop

    '20131004
mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code = ACS158.dbo." & flgPPO_Routing & ".PRV_spec1 " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_lAST_ORG],10) = left(ACS158.dbo." & flgPPO_Routing & ".[PRV_FAC/Off_Name], 10) AND " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_County_FA] = ACS158.dbo." & flgPPO_Routing & ".PRV_County " & _
    "where (" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code = '' or " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code is null) and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Country = 'Added' " & _
    "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Code = 'MAR' " & _
    "and len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) = '0'"
x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20131004
'Stop
'85
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Country], " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date,  " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, 'FA_4', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_lAST_ORG],10) = left(ACS158.dbo." & flgPPO_Routing & ".[PRV_FAC/Off_Name], 10) AND " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_County_FA] = ACS158.dbo." & flgPPO_Routing & ".PRV_County " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) = '0' and " & _
    "(len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) = '0' or ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME is null)  and " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'MEA' and " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_County_FA] = 'ALAMANCE' and " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.service_to is null " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130726 - added first name is null
'spErr = ""
'Stop

    '20131004
mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code = ACS158.dbo." & flgPPO_Routing & ".PRV_spec1 " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_lAST_ORG],10) = left(ACS158.dbo." & flgPPO_Routing & ".[PRV_FAC/Off_Name], 10) AND " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_County_FA] = ACS158.dbo." & flgPPO_Routing & ".PRV_County " & _
    "where (" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code = '' or " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code is null) and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Country = 'Added' " & _
    "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Code = 'MEA' " & _
    "and (len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) = '0' or ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME is null) "

x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20131004
'Stop

mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Country], " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date,  " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, 'FA_4', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_lAST_ORG],10) = left(ACS158.dbo." & flgPPO_Routing & ".[PRV_FAC/Off_Name], 10) AND " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_County_FA] = ACS158.dbo." & flgPPO_Routing & ".PRV_County " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) = '0' and " & _
    "(len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) = '0' or ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME is null)  and " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'MAR' and " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_County_FA] in ('ALAMANCE', 'ROCKINGHAM', 'GUILFORD') and " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.service_to is null " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

'spErr = ""
'Stop

    '20131004
mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code = ACS158.dbo." & flgPPO_Routing & ".PRV_spec1 " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_lAST_ORG],10) = left(ACS158.dbo." & flgPPO_Routing & ".[PRV_FAC/Off_Name], 10) AND " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_County_FA] = ACS158.dbo." & flgPPO_Routing & ".PRV_County " & _
    "where (" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code = '' or " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code is null) and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Country = 'Added' " & _
    "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Code = 'MAR' " & _
    "and (len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) = '0' or ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME is null) "

x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20131004

'Stop

' 5) if name as office, then like name in office
'I believe we build that out when we do the parsing.

' 2) we'll make a key off billing (normal)
flgClientBilling = "1"
        Call CreateBLI
' 1a) match on location key - only
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Country], " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date,  " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, '85_1', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_id = ACS158.dbo." & flgPPO_Routing & ".PRV_Prov_id and " & _
    "(ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'MEA' or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'MAR') and " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.service_to is null " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'spErr = ""

'Stop

    '20131004
mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code = ACS158.dbo." & flgPPO_Routing & ".PRV_spec1 " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_id = ACS158.dbo." & flgPPO_Routing & ".PRV_Prov_id and " & _
    "(ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'MEA' or ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'MAR') " & _
    "where (" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code = '' or " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code is null) and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Country = 'Added' "

x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20131004

'Stop
'write a match 1 or 2 in the edi_table when we find that match

'        Call CreateBLI
        'If Len(spErr) > 0 Then GoTo SP_SQL_Error

' 3) match on Tin, 1st init, 1st 5 of last, 1st 5 of addr (did 10 of addr)
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Country], " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date,  " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, '85_2', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_lAST_ORG],5) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_LAST_NAME, 5) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST], 1) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME, 1) AND " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_County] = ACS158.dbo." & flgPPO_Routing & ".PRV_County " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) > '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0' and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'MEA' and " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_County] = 'ALAMANCE' and " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.service_to is null " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

'spErr = ""
'Stop

'20131004
mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code = ACS158.dbo." & flgPPO_Routing & ".PRV_spec1 " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_lAST_ORG],5) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_LAST_NAME, 5) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST], 1) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME, 1) AND " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_County] = ACS158.dbo." & flgPPO_Routing & ".PRV_County " & _
    "where (" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code = '' or " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code is null) and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Country = 'Added' " & _
    "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Code = 'MEA' " & _
    "and len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) > '0'"
x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20131004

'Stop

mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Country], " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date,  " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, '85_2', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_lAST_ORG],5) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_LAST_NAME, 5) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST], 1) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME, 1) AND " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_County] = ACS158.dbo." & flgPPO_Routing & ".PRV_County " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) > '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0' and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'MAR' and " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_County] in ('ALAMANCE', 'ROCKINGHAM', 'GUILFORD') and " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.service_to is null " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

'Stop
    '20131004
mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code = ACS158.dbo." & flgPPO_Routing & ".PRV_spec1 " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_lAST_ORG],5) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_LAST_NAME, 5) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST], 1) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME, 1) AND " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_County] = ACS158.dbo." & flgPPO_Routing & ".PRV_County " & _
    "where (" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code = '' or " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code is null) and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Country = 'Added' " & _
    "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Code = 'MAR' " & _
    "and len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) > '0'"
x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20131004
'Stop
'spErr = ""
' 4) if no first/last -> 1st 5 of addr, tin, 1st 7 of office

mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Country], " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date,  " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, '85_3', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_lAST_ORG],10) = left(ACS158.dbo." & flgPPO_Routing & ".[PRV_FAC/Off_Name], 10) AND " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_County_FA] = ACS158.dbo." & flgPPO_Routing & ".PRV_County " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) = '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "(len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) = '0' or ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME is null)  and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'MEA' and " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_County_FA] = 'ALAMANCE' and " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.service_to is null " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20130726 - added is null first name
'Stop

    '20131004
mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code = ACS158.dbo." & flgPPO_Routing & ".PRV_spec1 " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_lAST_ORG],10) = left(ACS158.dbo." & flgPPO_Routing & ".[PRV_FAC/Off_Name], 10) AND " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_County_FA] = ACS158.dbo." & flgPPO_Routing & ".PRV_County " & _
    "where (" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code = '' or " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code is null) and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Country = 'Added' " & _
    "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Code = 'MEA' " & _
    "and len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) = '0'"
x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20131004
'Stop

mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Country], " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date,  " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, '85_3', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_lAST_ORG],10) = left(ACS158.dbo." & flgPPO_Routing & ".[PRV_FAC/Off_Name], 10) AND " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_County_FA] = ACS158.dbo." & flgPPO_Routing & ".PRV_County " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) = '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "(len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) = '0' or ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME is null)  and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'MAR' and " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_County_FA] in ('ALAMANCE', 'ROCKINGHAM', 'GUILFORD') and " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.service_to is null " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20130726 -added is null first name
' 5) if name as office, then like name in office
'Stop
'20131004
mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code = ACS158.dbo." & flgPPO_Routing & ".PRV_spec1 " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_lAST_ORG],10) = left(ACS158.dbo." & flgPPO_Routing & ".[PRV_FAC/Off_Name], 10) AND " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_County_FA] = ACS158.dbo." & flgPPO_Routing & ".PRV_County " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) = '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] = 'Added' and " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_County] = ACS158.dbo." & flgPPO_Routing & ".PRV_County " & _
    "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Code = 'MAR' "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20131004
'Stop
'20131004 - update to MED, change it back at the end
mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set PPO_Code = '561629757' where ppo_code = 'MED' "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20131004 - end
End If
End Function

Function ACS_External_Matching()

'**************************************************************************
'20121107 - hitting external here

If Len(flgPPO_Routing) > 1 Then
'orig - If flgPPO_Routing = "Y" Or flgPPO_Routing = "y" Then



'20130415 - make if stmt for only ACS158
If STRCLIENT_CODE = "ACS158" Then

'20130709 - dont need, doing above.
'20130529
'mainQry = "update inbound_EDI_Providers " & _
'          "set inbound_EDI_Providers.original_ppo = inbound_EDI_Providers.ppo_code "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130529 - end

'20130624 - comment out danny's BCN logic made it say "xxACS158" since we are doing it above in "test"
'20130710 - doing it for DMX
'20131218 - we are removing the flg_CLM08 bit, as Rick now says that we should continue to check for DMX...
'If UCase(STRCLIENT_CODE) = "ACS158" And (Left(Right(GS_8, 5), 3) = "224" Or Left(Right(GS_8, 5), 3) = "097") And flg_CLM08 <> "Y" Then

'20140423 - commenting this TIN only logic out.
'If UCase(STRCLIENT_CODE) = "ACS158" And (Left(Right(GS_8, 5), 3) = "224" Or Left(Right(GS_8, 5), 3) = "097") Then


'Dim rsGetMaxEff As New ADODB.Recordset
'Dim rsGetFee As New ADODB.Recordset
''Dim rsSelectInProv As New ADODB.Recordset

''danny
''rsGetMaxEff.Open "SELECT PRV_TIN, PRV_PPO, MAX(PRV_Eff_Date) AS Max_Eff_Date, PRV_Trm_Date " & _
                  "From ACS158.dbo." & flgPPO_Routing & " WHERE (PRV_Trm_Date IS NULL OR " & _
                  "PRV_Trm_Date = '' OR PRV_Trm_Date = ' ') GROUP BY PRV_TIN, PRV_PPO, PRV_Trm_Date " & _
                  "HAVING (PRV_PPO = 'BCN') ORDER BY PRV_TIN, Max_Eff_Date", shConn, adOpenDynamic, adLockOptimistic

''dave - modded danny to only get the tins from the table we have in inbound_edi_providers
'rsGetMaxEff.Open "SELECT PRV_TIN, PRV_PPO, MAX(PRV_Eff_Date) AS Max_Eff_Date, PRV_Trm_Date " & _
                  "From ACS158.dbo." & flgPPO_Routing & " inner join inbound_edi_providers on " & _
                  "ACS158.dbo.ACS_External_Provider_Lookup.prv_tin = inbound_edi_providers.[85_ssn_tin] where " & _
                  "(exists(select inbound_edi_providers.[85_ssn_tin] from inbound_edi_providers)) " & _
                  "and (PRV_Trm_Date IS NULL OR " & _
                  "PRV_Trm_Date = '' OR PRV_Trm_Date = ' ') GROUP BY PRV_TIN, PRV_PPO, PRV_Trm_Date " & _
                  "HAVING (PRV_PPO = 'DMX') ORDER BY PRV_TIN, Max_Eff_Date", shConn, adOpenDynamic, adLockOptimistic
''20130507
'DoEvents
'Do Until rsGetMaxEff.EOF = True
'    If rsGetFee.State = 1 Then rsGetFee.Close
'    rsGetFee.Open "SELECT PRV_Fee_Sched From ACS158.dbo." & flgPPO_Routing & " " & _
                  "WHERE (PRV_TIN = '" & rsGetMaxEff!PRV_TIN & "') " & _
                  "AND (PRV_PPO = '" & rsGetMaxEff!PRV_PPO & "') " & _
                  "AND (PRV_Eff_Date = '" & rsGetMaxEff!Max_Eff_Date & "')", shConn, adOpenDynamic, adLockOptimistic

''20130507
'DoEvents
'    shConn.Execute "SET IDENTITY_INSERT surehit.dbo.Inbound_EDI_Providers ON " & _
                   "INSERT INTO Inbound_EDI_Providers " & _
                   "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], " & _
                   "[85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], [82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, " & _
                   "UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, " & _
                   "FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                   "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, " & _
                   "ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_Code, In_File, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, " & _
                   "HCP01, Service_From, Service_To, Original_PPO, RefEI, RefSY, NPI, Ref_Count, RefF8, PPO_Plan, pricing, panel, sched, dtype, drate, contract, " & _
                   "contract2, contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, " & _
                   "NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent) " & _
                   "SELECT Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, " & _
                   "Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], " & _
                   "[85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                   "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, '" & Left(rsGetFee!PRV_Fee_Sched, 4) & "', " & _
                   "'" & rsGetMaxEff!Max_Eff_Date & "', '" & rsGetMaxEff!PRV_Trm_Date & "', '" & rsGetMaxEff!PRV_PPO & "', FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, 'Added', Pos, " & _
                   "ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, ZP4_Errors, BLI_Key, " & _
                   "ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, " & _
                   "Client_Code, In_File, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, " & _
                   "Original_PPO, RefEI, RefSY, NPI, Ref_Count, RefF8, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, contract_style, Release_Flag, " & _
                   "Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, NM187, HCP04, Pay_To, NM185_Pos, " & _
                   "[82_NPI] , [85_NPI], LMX_Tax_Type, Office_Sent " & _
                   "FROM Inbound_EDI_Providers AS Inbound_EDI_Providers_1 WHERE ([85_SSN_TIN] = '" & rsGetMaxEff!PRV_TIN & "')" & _
                   "SET IDENTITY_INSERT Inbound_EDI_Providers OFF"
''20130507
'DoEvents

'    rsGetMaxEff.MoveNext
'Loop

'rsGetMaxEff.Close
'spErr = ""
'End If
'20140423 - end commenting this TIN only logic out.

'20131218 - removing CLM08
'If STRCLIENT_CODE = "ACS158" And (Left(Right(GS_8, 5), 3) = "224" Or Left(Right(GS_8, 5), 3) = "097") And flg_CLM08 <> "Y" Then
If STRCLIENT_CODE = "ACS158" And (Left(Right(GS_8, 5), 3) = "224" Or Left(Right(GS_8, 5), 3) = "097") Then

'20210413 - Mandi says that they do not want DMX for the BLUE environment going forward:
If UCase(flgPrePend_PRV) <> "BLUE_" Then
    '20141230 - DMX logic only
    mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
        "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
        "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
        "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
        "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
        "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
        "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
        "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], ACS158.dbo." & flgPPO_Routing & ".PRV_Misc6 , " & _
        "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date,  " & _
        "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
        "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
        "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, 'FA_2', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
        "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
        "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
        "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
        "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
        "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_lAST_ORG] = ACS158.dbo." & flgPPO_Routing & ".PRV_LAST_NAME AND " & _
        "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST] = ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME " & _
        "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) > '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
        "len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0' and " & _
        "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'DMX' " & _
        "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF"
        x = ExecuteSQL2(mainQry, spErr, sqlRow)

mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], ACS158.dbo." & flgPPO_Routing & ".PRV_Misc6 , " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date,  " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, 'FA_2', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI] = ACS158.dbo." & flgPPO_Routing & ".PRV_NPI " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) > '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0' and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'DMX' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20141230 - end DMX logic

End If
'20210413 - end Mandis request for no more Dentemax in BLUE environment

'20130626
'peg says to try matching on the key by itself first:
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Country], " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date,  " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, '85_1', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_id = ACS158.dbo." & flgPPO_Routing & ".PRV_Prov_id and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCN' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'DMX' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'MAR' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'MEA' AND " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.service_to is null " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    '20141229 - added and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB'
    'and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'DMX'

'spErr = ""
'20130626
'Stop
'20131002 - new - spec code addition
'20131001 - set the spec_code
'ACS158.dbo." & flgPPO_Routing & ".prv_spec1
'inbound_EDI_Providers.Spec_Code
mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set spec_code = ACS158.dbo." & flgPPO_Routing & ".prv_spec1 " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_id = ACS158.dbo." & flgPPO_Routing & ".PRV_Prov_id and " & _
    "(ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCN' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'MAR' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'MEA') " & _
    "where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_id = ACS158.dbo." & flgPPO_Routing & ".PRV_Prov_id " & _
    "and ACS158.dbo." & flgPPO_Routing & ".prv_spec1 is not null and ACS158.dbo." & flgPPO_Routing & ".prv_spec1 <> '' " & _
    "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code is null or " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code = '' " & _
    "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code <> 'BCN' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'DMX' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code <> 'MAR' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code <> 'MEA' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Country = 'Added' " & _
    "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code = ACS158.dbo." & flgPPO_Routing & ".PRV_PPO "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20141229 - added and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB'
'and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'DMX'

'Stop

'''''''''''''''''''''''''''''''''
'20131004 - skip
'mainQry = "update surehit.dbo.Inbound_EDI_Providers set inbound_EDI_Providers.Spec_Code = ACS158.dbo." & flgPPO_Routing & ".PRV_spec1 " & _
    "From inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(inbound_EDI_Providers.[85_lAST_ORG],10) = left(ACS158.dbo." & flgPPO_Routing & ".[PRV_FAC/Off_Name], 10) AND " & _
    "inbound_EDI_Providers.[ZP4_County_FA] = ACS158.dbo." & flgPPO_Routing & ".PRV_County " & _
    "where len(inbound_EDI_Providers.[82_FIRST]) = '0' and inbound_EDI_Providers.[FA_Country] = 'Added' and " & _
    "inbound_EDI_Providers.[ZP4_County] = ACS158.dbo." & flgPPO_Routing & ".PRV_County " & _
    "and inbound_EDI_Providers.PPO_Code = 'MAR' "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20131004
''''''''''''''''''''''''''''''
'20131001 - end set the spec_code
'    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCN' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'MAR' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'MEA' AND inbound_EDI_Providers.service_to is null " & _

'20131002 - new - end

'20130506
'I dont think we need to delete anything yet, b/c you could have both BCN and other ppos assigned to same rec.
'mainQry = "delete from inbound_EDI_Providers from inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND left(inbound_EDI_Providers.[ZP4_ADDR1], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) and inbound_EDI_Providers.[85_NPI] = ACS158.dbo." & flgPPO_Routing & ".PRV_NPI_Group and inbound_EDI_Providers.PPO_Code = 'NonPar' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN'"
'mainQry = "delete from inbound_EDI_Providers from inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN and inbound_EDI_Providers.PPO_Code = 'NonPar' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO = 'BCN'"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130423 - end
'20130507
DoEvents

mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Country], " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date,  " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_lAST_ORG],5) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_LAST_NAME, 5) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST], 1) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME, 1) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) > '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0' and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCN' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'DMX' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    '20141229 - added and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB'
    'and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'DMX'

    '20130715 - took out:
    'and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'MAR' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'MEA'
    'Stop
'20131002 - new - spec code addition
'20131001 - set the spec_code
'ACS158.dbo." & flgPPO_Routing & ".prv_spec1
'inbound_EDI_Providers.Spec_Code
mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set spec_code = ACS158.dbo." & flgPPO_Routing & ".prv_spec1 " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_lAST_ORG],5) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_LAST_NAME, 5) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST], 1) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME, 1) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) " & _
    "where " & _
    "len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) > '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0' " & _
    "and ACS158.dbo." & flgPPO_Routing & ".prv_spec1 is not null and ACS158.dbo." & flgPPO_Routing & ".prv_spec1 <> '' " & _
    "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code is null or " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code = '' " & _
    "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code <> 'BCN' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'DMX' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code <> 'MAR' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code <> 'MEA' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Country = 'Added' " & _
    "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code = ACS158.dbo." & flgPPO_Routing & ".PRV_PPO "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    '20141229 added and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB'
    'Stop
'20131001 - end set the spec_code
'    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCN' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'MAR' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'MEA' AND inbound_EDI_Providers.service_to is null " & _

'20131002 - new - end
    '20130529 - removed: and inbound_EDI_Providers.PPO_Code = 'NonPar'
'20121113 - this was query to not get everything, but just first match, don't think its an issue with names.
'mainQry = "SET IDENTITY_INSERT surehit.dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO surehit.dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select inbound_EDI_Providers.Sub_Entity_Code, inbound_EDI_Providers.Sub_Type, inbound_EDI_Providers.Sub_Name, inbound_EDI_Providers.Sub_ID_Code_Qual, inbound_EDI_Providers.Sub_ID_Code, inbound_EDI_Providers.Sub_Entity_Code40, inbound_EDI_Providers.Sub_Type40, inbound_EDI_Providers.Sub_Name40, inbound_EDI_Providers.Sub_ID_Code_Qual40, inbound_EDI_Providers.Sub_ID_Code40, inbound_EDI_Providers.Tel_Number, inbound_EDI_Providers.Fax_Number,  " & _
    "inbound_EDI_Providers.[85_Entity_ID_Code], inbound_EDI_Providers.[85_Type], inbound_EDI_Providers.[85_Last_org], inbound_EDI_Providers.[85_First], inbound_EDI_Providers.[85_Middle], inbound_EDI_Providers.[85_Prefix], inbound_EDI_Providers.[85_Suffix], inbound_EDI_Providers.[85_ID_Code_Qual], inbound_EDI_Providers.[85_SSN_TIN], inbound_EDI_Providers.[85_Addr1], inbound_EDI_Providers.[85_Addr2], inbound_EDI_Providers.[85_City], inbound_EDI_Providers.[85_State], inbound_EDI_Providers.[85_Zip], inbound_EDI_Providers.[85_Country], " & _
    "inbound_EDI_Providers.BLI_ID, inbound_EDI_Providers.Claim_Num, inbound_EDI_Providers.[82_Entity_ID_Code], inbound_EDI_Providers.[82_Type], inbound_EDI_Providers.[82_Last_org], inbound_EDI_Providers.[82_First], inbound_EDI_Providers.[82_Middle], inbound_EDI_Providers.[82_Prefix], inbound_EDI_Providers.[82_Suffix], inbound_EDI_Providers.PRV_Degree, inbound_EDI_Providers.Spec_Code, inbound_EDI_Providers.Medicare_Number, inbound_EDI_Providers.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date,  " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, inbound_EDI_Providers.FA_Entity_ID_Code, inbound_EDI_Providers.FA_Type, inbound_EDI_Providers.FA_Last_Org, inbound_EDI_Providers.FA_Addr1, inbound_EDI_Providers.FA_Addr2, inbound_EDI_Providers.FA_City, inbound_EDI_Providers.FA_State, inbound_EDI_Providers.FA_Zip, inbound_EDI_Providers.FA_Country, inbound_EDI_Providers.Pos, inbound_EDI_Providers.ZP4_Addr1, inbound_EDI_Providers.ZP4_City, inbound_EDI_Providers.ZP4_State, inbound_EDI_Providers.ZP4_Zip, inbound_EDI_Providers.ZP4_Zip4, inbound_EDI_Providers.ZP4_County,  " & _
    "inbound_EDI_Providers.ZP4_leftovers, inbound_EDI_Providers.ZP4_DPVConfirm, inbound_EDI_Providers.ZP4_Addr2, inbound_EDI_Providers.ZP4_Errors, inbound_EDI_Providers.BLI_Key, inbound_EDI_Providers.ZP4_Addr1_FA, inbound_EDI_Providers.ZP4_City_FA, inbound_EDI_Providers.ZP4_State_FA, inbound_EDI_Providers.ZP4_Zip_FA, inbound_EDI_Providers.ZP4_Zip4_FA, inbound_EDI_Providers.ZP4_County_FA, inbound_EDI_Providers.ZP4_leftovers_FA, inbound_EDI_Providers.ZP4_DPVConfirm_FA, inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "inbound_EDI_Providers.Client_code, inbound_EDI_Providers.In_file, inbound_EDI_Providers.Net_Pay, inbound_EDI_Providers.Discount, inbound_EDI_Providers.HCP13Segment, inbound_EDI_Providers.CheckExternal, inbound_EDI_Providers.Err_type, inbound_EDI_Providers.Err_resolution, inbound_EDI_Providers.BLI_last_org, inbound_EDI_Providers.HCP01, inbound_EDI_Providers.Service_From, inbound_EDI_Providers.Service_To, inbound_EDI_Providers.Original_PPO, inbound_EDI_Providers.RefF8, inbound_EDI_Providers.RefEI, inbound_EDI_Providers.RefSY,  " & _
    "inbound_EDI_Providers.NPI, inbound_EDI_Providers.PPO_Plan, inbound_EDI_Providers.pricing, inbound_EDI_Providers.panel, inbound_EDI_Providers.sched, inbound_EDI_Providers.dtype, inbound_EDI_Providers.drate, inbound_EDI_Providers.contract, inbound_EDI_Providers.contract2, inbound_EDI_Providers.contract_style, inbound_EDI_Providers.Release_Flag, inbound_EDI_Providers.Lookup_Result, inbound_EDI_Providers.PPO_Sent, inbound_EDI_Providers.Match_Date, inbound_EDI_Providers.Match_File, inbound_EDI_Providers.Match_Net, inbound_EDI_Providers.Match_PRV,  " & _
    "inbound_EDI_Providers.NetChoice, inbound_EDI_Providers.Srule, inbound_EDI_Providers.COB, inbound_EDI_Providers.No_Loc , inbound_EDI_Providers.Ref_Count, inbound_EDI_Providers.NM187, inbound_EDI_Providers.HCP04, inbound_EDI_Providers.Pay_To, inbound_EDI_Providers.NM185_Pos, inbound_EDI_Providers.[82_NPI], inbound_EDI_Providers.LMX_Tax_Type, inbound_EDI_Providers.Office_Sent " & _
    "From inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND Left(inbound_EDI_Providers.[82_lAST_ORG],5) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_LAST_NAME, 5) AND left(inbound_EDI_Providers.[82_FIRST], 4) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME, 4) AND inbound_EDI_Providers.[ZP4_ADDR1] = ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1 and len(inbound_EDI_Providers.[82_FIRST]) > '0' order by ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date " & _
    "SET IDENTITY_INSERT Inbound_EDI_Providers OFF"
    'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'spErr = ""
'20130507
DoEvents

'delete #1
mainQry = "delete from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join " & _
          "ACS158.dbo." & flgPPO_Routing & " on " & _
          "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_lAST_ORG],5) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_LAST_NAME, 5) AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST], 1) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME, 1) AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) " & _
          "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) > '0' and " & _
          "len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0' and " & _
          "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
          "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCN' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'DMX' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB' AND BLI_KEY IN (SELECT BLI_KEY FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers GROUP BY BLI_KEY HAVING COUNT(BLI_KEY) > '1')"
          'Stop
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20141229 added and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB'

'20130529 - need to do it w/o the FA addr
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Country], " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date,  " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_lAST_ORG],5) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_LAST_NAME, 5) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST], 1) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME, 1) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) > '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0' and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCN' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'DMX' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"

    '20141229 added and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB'

    '20130715 - took out:
    'and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'MAR' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'MEA'
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    spErr = ""
    '20130507
    DoEvents

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set spec_code = ACS158.dbo." & flgPPO_Routing & ".prv_spec1 " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_lAST_ORG],5) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_LAST_NAME, 5) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST], 1) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME, 1) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) " & _
    "where " & _
    "len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) > '0' and " & _
    "len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0' and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCN' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB' " & _
    "and ACS158.dbo." & flgPPO_Routing & ".prv_spec1 is not null and ACS158.dbo." & flgPPO_Routing & ".prv_spec1 <> '' " & _
    "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code is null or " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code = '' " & _
    "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code <> 'BCN' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'DMX' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Country = 'Added' " & _
    "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code = ACS158.dbo." & flgPPO_Routing & ".PRV_PPO "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    'Stop

    '20141229 added and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB'

'Delete #2
'20131003 - ADDED "AND BLI_KEY IN (SELECT BLI_KEY FROM SUREHIT.DBO.INBOUND_EDI_PROVIDERS GROUP BY BLI_KEY HAVING COUNT(BLI_KEY) > '1')"
mainQry = "delete from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join " & _
    "ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_lAST_ORG],5) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_LAST_NAME, 5) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST], 1) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME, 1) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) " & _
    "where len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) > '0' and " & _
    "len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0' and " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCN' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'DMX' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB' AND BLI_KEY IN (SELECT BLI_KEY FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers GROUP BY BLI_KEY HAVING COUNT(BLI_KEY) > '1')"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    'end 20130529

    '20141229 added and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB'
End If

'20130507
DoEvents




'20131218 - removing clm08
'20130415 - make if stmt for only ACS158
'If UCase(STRCLIENT_CODE) = "ACS158" And flg_CLM08 <> "Y" Then
If UCase(STRCLIENT_CODE) = "ACS158" Then

mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Country], " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date, " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_lAST_ORG], 10) = left(ACS158.dbo." & flgPPO_Routing & ".[prv_fac/off_name], 10) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) " & _
    "where " & _
    "len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) = '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "(len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) = '0' or ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME is null)  and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCN' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'DMX' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"

    '20141229 added and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB'

    '20130726 - added is null first name
    '20130715 - took out:
    'and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'MAR' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'MEA'

'20130529 - removed:  and inbound_EDI_Providers.PPO_Code = 'NonPar'
'20130507
DoEvents

    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'spErr = ""

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set spec_code = ACS158.dbo." & flgPPO_Routing & ".prv_spec1 " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_lAST_ORG], 10) = left(ACS158.dbo." & flgPPO_Routing & ".[prv_fac/off_name], 10) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) " & _
    "where " & _
    "len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) = '0' and " & _
    "len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) = '0' and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCN' " & _
    "and ACS158.dbo." & flgPPO_Routing & ".prv_spec1 is not null and ACS158.dbo." & flgPPO_Routing & ".prv_spec1 <> '' " & _
    "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code is null or " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code = '' " & _
    "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code <> 'BCN' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'DMX' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Country = 'Added' " & _
    "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code = ACS158.dbo." & flgPPO_Routing & ".PRV_PPO "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    '20141229 added and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB'
    'Stop

'delete #3
mainQry = "delete from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join " & _
"ACS158.dbo." & flgPPO_Routing & " on " & _
"" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
"Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_lAST_ORG], 10) = left(ACS158.dbo." & flgPPO_Routing & ".[prv_fac/off_name], 10) AND " & _
"left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) where " & _
"len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) = '0'  and " & _
"(len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) = '0' or ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME is null)  and " & _
"" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
"ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCN' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'DMX' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB' AND BLI_KEY IN (SELECT BLI_KEY FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers GROUP BY BLI_KEY HAVING COUNT(BLI_KEY) > '1') "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20141229 added and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB'
'20130726 - added is null first name

'20130529 - need to do it w/o the FA addr
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Country], " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date, " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_lAST_ORG], 10) = left(ACS158.dbo." & flgPPO_Routing & ".[prv_fac/off_name], 10) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) " & _
    "where " & _
    "len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) = '0' and " & _
    "(len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) = '0' or ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME is null)  and " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCN' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'DMX' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"
    '20141229 added and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB'
    '20130726 - added is null first name
    '20130715 - took out:
    'and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'MAR' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'MEA'
    DoEvents
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'    spErr = ""

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set spec_code = ACS158.dbo." & flgPPO_Routing & ".prv_spec1 " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_lAST_ORG], 10) = left(ACS158.dbo." & flgPPO_Routing & ".[prv_fac/off_name], 10) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) " & _
    "where " & _
    "len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) = '0' and " & _
    "(len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) = '0' or ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME is null)  and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCN' " & _
    "and ACS158.dbo." & flgPPO_Routing & ".prv_spec1 is not null and ACS158.dbo." & flgPPO_Routing & ".prv_spec1 <> '' " & _
    "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code is null or " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code = '' " & _
    "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code <> 'BCN' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'DMX' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Country = 'Added' " & _
    "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code = ACS158.dbo." & flgPPO_Routing & ".PRV_PPO "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20141229 added and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB'
    'Stop

'delete #4 - it hgappens here.
    mainQry = "delete from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join " & _
    "ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_lAST_ORG], 10) = left(ACS158.dbo." & flgPPO_Routing & ".[prv_fac/off_name], 10) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) where " & _
    "len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) = '0'  and " & _
    "(len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) = '0' or ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME is null)  and " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCN' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'DMX' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB' AND BLI_KEY IN (SELECT BLI_KEY FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers GROUP BY BLI_KEY HAVING COUNT(BLI_KEY) > '1') "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20141229 added and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB'
    '20130726 - added is null first name
'20130529 end
End If

'20131218 - removing the clm08
'20130415 - make if stmt for only ACS158
'If UCase(STRCLIENT_CODE) = "ACS158" And flg_CLM08 <> "Y" Then
If UCase(STRCLIENT_CODE) = "ACS158" Then

'20130507
DoEvents

mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Country], " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date, " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_NPI] = ACS158.dbo." & flgPPO_Routing & ".PRV_NPI_Group " & _
    "where " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_NPI] is not null and " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCN' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'DMX' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"
    '20141229 added and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB'
    '20140423 - removed from above
    'in from
    '    "left(inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) and " & _
    'in where
    '    "len(inbound_EDI_Providers.[82_FIRST]) = '0' and " & _
    '    "(len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) = '0' or ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME is null)  and " & _



    '20130726 - added is null first name
    '20130715 - took out:
    'and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'MAR' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'MEA'

    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130529 - removed: and inbound_EDI_Providers.PPO_Code = 'NonPar'
'20130507
DoEvents

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set spec_code = ACS158.dbo." & flgPPO_Routing & ".prv_spec1 " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_NPI] = ACS158.dbo." & flgPPO_Routing & ".PRV_NPI_Group " & _
    "where " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_NPI] is not null and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCN' " & _
    "and ACS158.dbo." & flgPPO_Routing & ".prv_spec1 is not null and ACS158.dbo." & flgPPO_Routing & ".prv_spec1 <> '' " & _
    "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code is null or " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code = '' " & _
    "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code <> 'BCN' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'DMX' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Country = 'Added' " & _
    "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code = ACS158.dbo." & flgPPO_Routing & ".PRV_PPO "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    '20141229 added and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB'
    '20140423 - removed from above
    'in from
    '    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) and " & _
    'in where
    '    "len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) = '0' and " & _
    '    "(len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) = '0' or ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME is null)  and " & _


    'Stop
'spErr = ""

'delete #5
mainQry = "delete from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join " & _
"ACS158.dbo." & flgPPO_Routing & " on " & _
"" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
"" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_NPI] = ACS158.dbo." & flgPPO_Routing & ".PRV_NPI_Group where " & _
"" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_NPI] is not null and " & _
"" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
"ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCN' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'DMX' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB' AND BLI_KEY IN (SELECT BLI_KEY FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers GROUP BY BLI_KEY HAVING COUNT(BLI_KEY) > '1') " & _
"SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"

    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20141229 added and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB'
'20140423 - removed from above
'in from
'   "left(inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) and " & _
'in where
'   "len(inbound_EDI_Providers.[82_FIRST]) = '0' and " & _
'   "(len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) = '0' or ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME is null) " & _



'20130726 - added is null first name
'20130529 - removed: and inbound_EDI_Providers.PPO_Code = 'NonPar'


mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Country], " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date, " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_NPI] = ACS158.dbo." & flgPPO_Routing & ".PRV_NPI_Group " & _
    "where " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_NPI] is not null and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' " & _
    "and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCN' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'DMX' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"
    '20141229 added and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB'
    '20140423 - removed the following from the query:
    'in the from
    '    "left(inbound_EDI_Providers.[ZP4_ADDR1], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) and " & _
    'in the where
    '    "len(inbound_EDI_Providers.[82_FIRST]) = '0' and " & _
    '    "(len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) = '0' or ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME is null) " & _

    '20130726 - added is null first name
    '20130715 - took out:
    'and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'MAR' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'MEA'
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    DoEvents
    'spErr = ""

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set spec_code = ACS158.dbo." & flgPPO_Routing & ".prv_spec1 " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_NPI] = ACS158.dbo." & flgPPO_Routing & ".PRV_NPI_Group " & _
    "where " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_NPI] is not null and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCN' " & _
    "and ACS158.dbo." & flgPPO_Routing & ".prv_spec1 is not null and ACS158.dbo." & flgPPO_Routing & ".prv_spec1 <> '' " & _
    "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code is null or " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code = '' " & _
    "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code <> 'BCN' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'DMX' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Country = 'Added' " & _
    "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code = ACS158.dbo." & flgPPO_Routing & ".PRV_PPO "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20141229 added and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB'
    '20160423 - removed from above
    'in from
    '    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) and " & _
    'in where
    '    "len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) = '0' and " & _
    '    "(len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) = '0' or ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME is null)  and " & _


    'Stop
'delete #6
    mainQry = "delete from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join " & _
    "ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_NPI] = ACS158.dbo." & flgPPO_Routing & ".PRV_NPI_Group where " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_NPI] is not null and " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCN' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'DMX' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB' AND BLI_KEY IN (SELECT BLI_KEY FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers GROUP BY BLI_KEY HAVING COUNT(BLI_KEY) > '1') "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20141229 added and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB'
    '20140423 - removed from above
    'in from
    '    "left(inbound_EDI_Providers.[ZP4_ADDR1], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) and " & _
    'in where
    '    "len(inbound_EDI_Providers.[82_FIRST]) = '0' and " & _
    '    "(len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) = '0' or ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME is null) " & _

'20130726 - added is null first name
End If

'20131218 - removing the clm08
'If UCase(STRCLIENT_CODE) = "ACS158" And flg_CLM08 <> "Y" Then
If UCase(STRCLIENT_CODE) = "ACS158" Then

'20130507
DoEvents

mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Country], " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date,  " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_lAST_ORG],5) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_LAST_NAME, 5) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST], 1) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME, 1) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) " & _
    "where " & _
    "len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) > '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0' and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCN' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'DMX' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"
    '20141229 added and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB'
    '20130715 - took out:
    'and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'MAR' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'MEA'
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130529 - removed: and inbound_EDI_Providers.PPO_Code = 'NonPar'
'20130507
DoEvents

'spErr = ""
mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set spec_code = ACS158.dbo." & flgPPO_Routing & ".prv_spec1 " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_lAST_ORG],5) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_LAST_NAME, 5) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST], 1) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME, 1) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) " & _
    "where " & _
    "len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) > '0' and " & _
    "len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0' and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCN' " & _
    "and ACS158.dbo." & flgPPO_Routing & ".prv_spec1 is not null and ACS158.dbo." & flgPPO_Routing & ".prv_spec1 <> '' " & _
    "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code is null or " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code = '' " & _
    "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code <> 'BCN' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'DMX' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Country = 'Added' " & _
    "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code = ACS158.dbo." & flgPPO_Routing & ".PRV_PPO "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    'Stop
    '20141229 added and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB'

'delete #7
mainQry = "delete from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join " & _
"ACS158.dbo." & flgPPO_Routing & " on " & _
"" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
"Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_lAST_ORG],5) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_LAST_NAME, 5) AND " & _
"left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST], 1) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME, 1) AND " & _
"left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) where " & _
"len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) > '0' and " & _
"len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0' and " & _
"" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
"ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCN' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'DMX' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB' AND BLI_KEY IN (SELECT BLI_KEY FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers GROUP BY BLI_KEY HAVING COUNT(BLI_KEY) > '1') "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20141229 added and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB'
'20130529 - removed: and inbound_EDI_Providers.PPO_Code = 'NonPar'
'20130507
DoEvents

'20130703 - Gerard says to delete, doing above. - but for MAR/MEA/BCN?
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Country], " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date, " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_lAST_ORG], 10) = left(ACS158.dbo." & flgPPO_Routing & ".[prv_fac/off_name], 10) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) " & _
    "where " & _
    "len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) = '0' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "(len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) = '0' or ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME is null)  and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCN' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'DMX' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"
    '20141229 added and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB'
    '20130726 - added is null first name
    '20130715 - took out:
    'and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'MAR' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'MEA'
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'spErr = ""
'20130529 - removed: and inbound_EDI_Providers.PPO_Code = 'NonPar'

'spErr = ""
mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set spec_code = ACS158.dbo." & flgPPO_Routing & ".prv_spec1 " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_lAST_ORG], 10) = left(ACS158.dbo." & flgPPO_Routing & ".[prv_fac/off_name], 10) AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) " & _
    "where " & _
    "len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) = '0' and " & _
    "(len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) = '0' or ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME is null)  and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCN' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB' " & _
    "and ACS158.dbo." & flgPPO_Routing & ".prv_spec1 is not null and ACS158.dbo." & flgPPO_Routing & ".prv_spec1 <> '' " & _
    "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code is null or " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code = '' " & _
    "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code <> 'BCN' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'DMX' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Country = 'Added' " & _
    "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code = ACS158.dbo." & flgPPO_Routing & ".PRV_PPO "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    'Stop
    '20141229 added and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB'
'delete #8
mainQry = "delete from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join " & _
"ACS158.dbo." & flgPPO_Routing & " on " & _
"" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
"Left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_lAST_ORG], 10) = left(ACS158.dbo." & flgPPO_Routing & ".[prv_fac/off_name], 10) AND " & _
"left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) where " & _
"len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) = '0' and " & _
"(len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) = '0' or ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME is null)  and " & _
"" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
"ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCN' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'DMX' AND BLI_KEY IN (SELECT BLI_KEY FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers GROUP BY BLI_KEY HAVING COUNT(BLI_KEY) > '1')"
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20141229 added and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB'
'20130726 - added is null first name

mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Entity_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Type40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_Name40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code_Qual40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Sub_ID_Code40, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Tel_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Fax_Number,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_ID_Code_Qual], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr1], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Addr2], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_City], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_State], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Zip], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_Country], " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_ID, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Claim_Num, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Entity_ID_Code], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Type], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Last_org], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_First], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Middle], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Prefix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_Suffix], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PRV_Degree, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicare_Number, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Medicaid_Number, ACS158.dbo." & flgPPO_Routing & ".prv_Fee_Sched, ACS158.dbo." & flgPPO_Routing & ".PRV_eff_date, " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_trm_date, ACS158.dbo." & flgPPO_Routing & ".prv_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Entity_ID_Code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Last_Org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip, 'Added', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_Key, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Addr1_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_City_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_State_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip4_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_County_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_leftovers_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_DPVConfirm_FA, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Errors_FA,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Client_code, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.In_file, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Net_Pay, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Discount, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP13Segment, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.CheckExternal, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Err_resolution, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.BLI_last_org, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP01, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_From, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Service_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Original_PPO, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefF8, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefEI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.RefSY,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NPI, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Plan, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.pricing, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.panel, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.sched, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.dtype, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.drate, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract2, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.contract_style, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Release_Flag, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Lookup_Result, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.PPO_Sent, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Date, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_File, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_Net, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Match_PRV,  " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NetChoice, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Srule, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.COB, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.No_Loc , " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Ref_Count, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM187, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.HCP04, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Pay_To, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.NM185_Pos, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_NPI], " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.LMX_Tax_Type, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) and " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_NPI] = ACS158.dbo." & flgPPO_Routing & ".PRV_NPI_Group " & _
    "where " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_NPI] is not null and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) = '0' and " & _
    "(len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) = '0' or ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME is null)  and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCN' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'DMX' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers OFF"
    '20141229 added and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB'
    '20130726 - added is null first name
    '20130715 - took out:
    'and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'MAR' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'MEA'
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'spErr = ""
'20130529 - removed: and inbound_EDI_Providers.PPO_Code = 'NonPar'
'20130507
DoEvents

'spErr = ""
mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set spec_code = ACS158.dbo." & flgPPO_Routing & ".prv_spec1 " & _
    "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) and " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_NPI] = ACS158.dbo." & flgPPO_Routing & ".PRV_NPI_Group " & _
    "where " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_NPI] is not null and " & _
    "len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) = '0' and " & _
    "(len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) = '0' or ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME is null)  and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCN' " & _
    "and ACS158.dbo." & flgPPO_Routing & ".prv_spec1 is not null and ACS158.dbo." & flgPPO_Routing & ".prv_spec1 <> '' " & _
    "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code is null or " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code = '' " & _
    "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code <> 'BCN' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'DMX' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Country = 'Added' " & _
    "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code = ACS158.dbo." & flgPPO_Routing & ".PRV_PPO "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20141229 added and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB'
    'Stop

'delete #9
mainQry = "delete from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers join " & _
"ACS158.dbo." & flgPPO_Routing & " on " & _
"" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
"left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[ZP4_ADDR1], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) and " & _
"" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_NPI] = ACS158.dbo." & flgPPO_Routing & ".PRV_NPI_Group where " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[85_NPI] is not null and " & _
    "" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "len(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[82_FIRST]) = '0' and " & _
    "(len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) = '0' or ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME is null)  and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCN' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'DMX' and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB' AND BLI_KEY IN (SELECT BLI_KEY FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers GROUP BY BLI_KEY HAVING COUNT(BLI_KEY) > '1') "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20141229 added and ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCB'
'20130726 - added is null first name
'20130321 - end



    'If Len(spErr) > 0 Then GoTo SP_SQL_Error

'20130403 - if we delete where we falsely assigned MEDALAM (MEA) based on SBR (which is refF8 field) will we be good?
'orig:
'mainQry = "delete from inbound_EDI_Providers " & _
          "where inbound_EDI_Providers.ppo_code = 'MEA' " & _
          "and inbound_edi_providers.reff8 not in (" & _
          "select sbr_group from ACS158.dbo.ACS158_Medalam_Group ) "
mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
          "set " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code = " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.original_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.effective_date = '' " & _
          "where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code = 'MEA' " & _
          "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.reff8 not in (" & _
          "select sbr_group from ACS158.dbo.ACS158_Medalam_Group ) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20130603
mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
          "set " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code = " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.original_ppo, " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.effective_date = '' " & _
          "where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code = 'MAR' " & _
          "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.reff8 not in (" & _
          "select sbr_group from ACS158.dbo.ACS158_Medarmc_Group ) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'bitches
        mainQry = "Update a SET a.Effective_Date = b.Eff_Date from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers a, PPO_Xref b " & _
                  "WHERE a.Client_Code=b.Client_Code " & _
                  "AND a.PPO_code=b.inbound_ppo_code " & _
                  "AND len(b.Eff_Date)>0 AND (len(a.Effective_Date) = 0 or a.Effective_Date is null)"
        x = ExecuteSQL2(mainQry, spErr, sqlRow)

        mainQry = "Update a SET a.Termination_Date = '99999999' from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers a " & _
                  "WHERE a.PPO_Code = a.Original_PPO " & _
                  "AND len(a.Termination_Date) < 8 "
        x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130507
DoEvents

'mainQry = "DELETE FROM Temp_Secondary WHERE temp_key NOT IN(" & _
        "Select min(temp_key) From Temp_Secondary Group By bli,ppo)"

'20130418 - we want to delete where ppo <> MEA, where we have an MEA assigned.
mainQry = "delete from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
          "where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code <> 'MEA' " & _
          "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_key in (" & _
          "select bli_key from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code = 'MEA' ) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20130603 - we want to delete where ppo <> MAR, where we have an MAR assigned.
mainQry = "delete from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
          "where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code <> 'MAR' " & _
          "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.bli_key in (" & _
          "select bli_key from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code = 'MAR' ) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20130507
DoEvents

'these are are deletes we've moved:
'delete #1
'mainQry = "delete from inbound_EDI_Providers from inbound_EDI_Providers join " & _
          "ACS158.dbo." & flgPPO_Routing & " on " & _
          "inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
          "Left(inbound_EDI_Providers.[82_lAST_ORG],5) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_LAST_NAME, 5) AND " & _
          "left(inbound_EDI_Providers.[82_FIRST], 1) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME, 1) AND " & _
          "left(inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) " & _
          "where len(inbound_EDI_Providers.[82_FIRST]) > '0' and " & _
          "inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
          "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCN'"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)

'delete #2
 '   mainQry = "delete from inbound_EDI_Providers from inbound_EDI_Providers join " & _
    "ACS158.dbo." & flgPPO_Routing & " on " & _
    "inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(inbound_EDI_Providers.[82_lAST_ORG],5) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_LAST_NAME, 5) AND " & _
    "left(inbound_EDI_Providers.[82_FIRST], 1) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME, 1) AND " & _
    "left(inbound_EDI_Providers.[ZP4_ADDR1], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) " & _
    "where len(inbound_EDI_Providers.[82_FIRST]) > '0' and " & _
    "inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCN'"
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)

'delete #3
'mainQry = "delete from inbound_EDI_Providers from inbound_EDI_Providers join " & _
"ACS158.dbo." & flgPPO_Routing & " on " & _
"inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
"Left(inbound_EDI_Providers.[85_lAST_ORG], 10) = left(ACS158.dbo." & flgPPO_Routing & ".[prv_fac/off_name], 10) AND " & _
"left(inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) where " & _
"len(inbound_EDI_Providers.[82_FIRST]) = '0'  and " & _
"inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
"ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCN'"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)

'delete #4
'    mainQry = "delete from inbound_EDI_Providers from inbound_EDI_Providers join " & _
    "ACS158.dbo." & flgPPO_Routing & " on " & _
    "inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "Left(inbound_EDI_Providers.[85_lAST_ORG], 10) = left(ACS158.dbo." & flgPPO_Routing & ".[prv_fac/off_name], 10) AND " & _
    "left(inbound_EDI_Providers.[ZP4_ADDR1], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) where " & _
    "len(inbound_EDI_Providers.[82_FIRST]) = '0'  and " & _
    "inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCN'"
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)

'delete #5
'mainQry = "delete from inbound_EDI_Providers from inbound_EDI_Providers join " & _
"ACS158.dbo." & flgPPO_Routing & " on " & _
"inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
"left(inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) and " & _
"inbound_EDI_Providers.[85_NPI] = ACS158.dbo." & flgPPO_Routing & ".PRV_NPI_Group where " & _
"inbound_EDI_Providers.[85_NPI] is not null and " & _
"len(inbound_EDI_Providers.[82_FIRST]) = '0' and " & _
"inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
"ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCN' " & _
"SET IDENTITY_INSERT Inbound_EDI_Providers OFF"
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)

'delete #6
'    mainQry = "delete from inbound_EDI_Providers from inbound_EDI_Providers join " & _
    "ACS158.dbo." & flgPPO_Routing & " on " & _
    "inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
    "left(inbound_EDI_Providers.[ZP4_ADDR1], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) and " & _
    "inbound_EDI_Providers.[85_NPI] = ACS158.dbo." & flgPPO_Routing & ".PRV_NPI_Group where " & _
    "inbound_EDI_Providers.[85_NPI] is not null and " & _
    "len(inbound_EDI_Providers.[82_FIRST]) = '0' and " & _
    "inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCN' " & _
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)

'delete #7
'mainQry = "delete from inbound_EDI_Providers from inbound_EDI_Providers join " & _
"ACS158.dbo." & flgPPO_Routing & " on " & _
"inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
"Left(inbound_EDI_Providers.[82_lAST_ORG],5) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_LAST_NAME, 5) AND " & _
"left(inbound_EDI_Providers.[82_FIRST], 1) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME, 1) AND " & _
"left(inbound_EDI_Providers.[ZP4_ADDR1], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) where " & _
"len(inbound_EDI_Providers.[82_FIRST]) > '0' and " & _
"inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
"ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCN' "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)

'delete #8
'mainQry = "delete from inbound_EDI_Providers from inbound_EDI_Providers join " & _
"ACS158.dbo." & flgPPO_Routing & " on " & _
"inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
"Left(inbound_EDI_Providers.[85_lAST_ORG], 10) = left(ACS158.dbo." & flgPPO_Routing & ".[prv_fac/off_name], 10) AND " & _
"left(inbound_EDI_Providers.[ZP4_ADDR1], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) where " & _
"len(inbound_EDI_Providers.[82_FIRST]) = '0' and " & _
"inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
"ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCN'"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)

'delete #9
'mainQry = "delete from inbound_EDI_Providers from inbound_EDI_Providers join " & _
"ACS158.dbo." & flgPPO_Routing & " on " & _
"inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND " & _
"left(inbound_EDI_Providers.[ZP4_ADDR1], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) and " & _
"inbound_EDI_Providers.[85_NPI] = ACS158.dbo." & flgPPO_Routing & ".PRV_NPI_Group where " & _
    "inbound_EDI_Providers.[85_NPI] is not null and " & _
    "inbound_EDI_Providers.[FA_Country] <> 'Added' and " & _
    "len(inbound_EDI_Providers.[82_FIRST]) = '0' and " & _
    "ACS158.dbo." & flgPPO_Routing & ".PRV_PPO <> 'BCN'"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20130418 - end
'end 20130403
End If
    '20121108 - to ensure counts

End If
        mainQry = "Select Count(BLI_key) As Total FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
            "WHERE in_file='" & inputFile & "'"
        x = ExecuteSQL(mainQry, rscol, rsmodal)
        cntClaims1 = rscol(0, 0)

'20130507
DoEvents

    '20121108 - end count
End If

End Function

Function ACS_Zip_Matching()

'**************************************************************************
'20121107 - hitting external here

If Len(flgPPO_Routing) > 1 Then
'orig - If flgPPO_Routing = "Y" Or flgPPO_Routing = "y" Then



'20130415 - make if stmt for only ACS158
If STRCLIENT_CODE = "ACS158" Then


'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
          "set " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code = 'MEA' " & _
          "where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code = '561629757' " & _
          "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.reff8 in (" & _
          "select sbr_group from ACS158.dbo.ACS158_Medalam_Group ) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
          "set " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code = 'MEA' " & _
          "where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code = '561629757' " & _
          "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.reff8 in (" & _
          "select sbr_group from ACS158.dbo.ACS158_Medalam_Group ) " & _
          "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip in (" & _
          "select med_zip_codes from ACS158.dbo.MED_external_Zips where ACS158.dbo.MED_external_Zips.Med_County_name = 'Alamance County') "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
          "set " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code = 'MEA' " & _
          "where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code = '561629757' " & _
          "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.reff8 in (" & _
          "select sbr_group from ACS158.dbo.ACS158_Medalam_Group ) " & _
          "and left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip,5) in (" & _
          "select med_zip_codes from ACS158.dbo.MED_external_Zips where ACS158.dbo.MED_external_Zips.Med_County_name = 'Alamance County') "
x = ExecuteSQL2(mainQry, spErr, sqlRow)


'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
          "set " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code = 'MAR' " & _
          "where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code = '561629757' " & _
          "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.reff8 in (" & _
          "select sbr_group from ACS158.dbo.ACS158_Medarmc_Group ) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)


mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
          "set " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code = 'MAR' " & _
          "where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code = '561629757' " & _
          "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.reff8 in (" & _
          "select sbr_group from ACS158.dbo.ACS158_Medarmc_Group ) " & _
          "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ZP4_Zip in (" & _
          "select med_zip_codes from ACS158.dbo.MED_external_Zips ) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
          "set " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code = 'MAR' " & _
          "where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code = '561629757' " & _
          "and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.reff8 in (" & _
          "select sbr_group from ACS158.dbo.ACS158_Medarmc_Group ) " & _
          "and left(" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.FA_Zip,5) in (" & _
          "select med_zip_codes from ACS158.dbo.MED_external_Zips ) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If
    '20121108 - to ensure counts
        mainQry = "Select Count(BLI_key) As Total FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
            "WHERE in_file='" & inputFile & "'"
        x = ExecuteSQL(mainQry, rscol, rsmodal)
        cntClaims1 = rscol(0, 0)

'20130507
DoEvents

    '20121108 - end count
End If

If flg_CLM08 = "Y" Then

mainQry = "Drop TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_CLM08_Mod_Table] "
x = ExecuteSQL(mainQry, rscol, rsmodal)

mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_CLM08_Mod_Table](" & _
    "[Claim_Number] [varchar](50) NULL, " & _
    "[BLI_Key] [varchar](20) NULL) "
x = ExecuteSQL(mainQry, rscol, rsmodal)


'20140403 - need to set blank service_from dates to todays date
SQL = "UPDATE    " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
      "Set Service_From = Convert(VarChar(8), GETDATE(), 112) " & _
      "where service_From = '' or service_from is null "
x = ExecuteSQL2(SQL, spErr, sqlRow)
'20140403 - end

'20140403 - need to set PPO_Code = 'NONPAR' where the PPO_Code = BCB and Service_From is less than effective_date
'20140909 - and upin_number needs to blanked
SQL = "UPDATE    " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
      "Set PPO_Code = 'NONPAR', upin_number = '' where (PPO_Code = 'BCN' or PPO_Code = 'BCB') " & _
      "and service_From < effective_date "
x = ExecuteSQL2(SQL, spErr, sqlRow)
'20141229 added or PPO_Code = 'BCB'
'20140403 - end

'20140403 - need to set PPO_Code = 'NONPAR' where the PPO_Code = BCB and Service_From is less than effective_date
'20140909 - and upin_number needs to blanked
SQL = "UPDATE    " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
      "Set PPO_Code = 'NONPAR', upin_number = '' where (PPO_Code = 'BCN' or PPO_Code = 'BCB') " & _
      "and service_From > termination_date and len(ltrim(rtrim(termination_date))) = 8"
x = ExecuteSQL2(SQL, spErr, sqlRow)
'20141229 added or PPO_Code = 'BCB'
'20140403 - end


'this should have just populated our table with a list of records that have a par association
'so if the code is in this table, we do NOT want to change the CLM08 segment.
SQL = "delete from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
      "where PPO_Code = 'NONPAR' and bli_key in (select bli_key from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
      "where ppo_code <> 'NONPAR') "
x = ExecuteSQL2(SQL, spErr, sqlRow)


SQL = "INSERT INTO " & STRCLIENT_CODE & ".dbo.[Temp_CLM08_Mod_Table] " & _
      "(Claim_Number, BLI_Key ) " & _
      "SELECT DISTINCT Claim_Num, BLI_Key " & _
      "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
      "WHERE     ((upper(PPO_Code) = 'BCN') or (upper(PPO_Code) = 'BCB')) "
x = ExecuteSQL2(SQL, spErr, sqlRow)
'20141229 added or PPO_Code = 'BCB'


SQL = "INSERT INTO " & STRCLIENT_CODE & ".dbo.[Temp_CLM08_Mod_Table] " & _
      "(Claim_Number, BLI_Key ) " & _
      "SELECT distinct Claim_Num, BLI_Key " & _
      "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
      "WHERE ZP4_State_FA <> 'NC' "
x = ExecuteSQL2(SQL, spErr, sqlRow)
End If


End Function

'20220728 - copied from Advantek program
Function Advantek_Is_The_TIN_New()
'20150825 - this will compare the inbound claim TINs to see if this TIN is new.  If this TIN is new,
'then we will not be passing the physician name, 82 spec, nor 82 NPI
Dim objFS
Dim fs As New FileSystemObject
Dim rsfiles As New ADODB.Recordset
Dim strExport As String
    
'Stop
If UCase(STRCLIENT_CODE) = "ADVANTEK" Then

'Stop
'we need Advantek_Tin populated
'20150825
    '20150413 - copy new tins into table Export_Advantek_Tin
    mainQry = "truncate table " & STRCLIENT_CODE & ".dbo.Export_Advantek_TIN "
          
          x = ExecuteSQL2(mainQry, spErr, sqlRow)

'dont need this
'    mainQry = "insert into " & STRCLIENT_CODE & ".dbo.Export_Advantek_TIN " & _
          "select distinct([85_SSN_Tin]) from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
          "where [85_SSN_Tin] not in (select isnull(tin,space(0)) from " & STRCLIENT_CODE & ".dbo.Advantek_TIN) "
          
'          x = ExecuteSQL2(mainQry, spErr, sqlRow)
     '20150413 - end
    'Stop 'we need this view created before we can drop it.

    mainQry = "DROP VIEW [dbo].[View_edi_providers_" & STRCLIENT_CODE & "]"
    'shConn.Execute "DROP VIEW [dbo].[View_edi_providers_" & STRCLIENT_CODE & "]"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    If spErr Like "*Cannot drop*" Then spErr = ""
     
    shConn.Execute "CREATE VIEW [dbo].[View_edi_providers_" & STRCLIENT_CODE & "] AS " & _
            "SELECT isnull([85_SSN_TIN],space(0)) as TIN " & _
            "From " & STRCLIENT_CODE & ".[dbo].EDI_Providers " & _
            "GROUP BY [85_SSN_TIN] "
     
    shConn.Execute "truncate table " & STRCLIENT_CODE & ".dbo.Advantek_TIN "

    'mainQry = "insert into " & STRCLIENT_CODE & ".dbo.Advantek_TIN " & _
    '      "select isnull(TIN,space(0)) from [dbo].[View_edi_providers_" & STRCLIENT_CODE & "] "
    '      x = ExecuteSQL2(mainQry, spErr, sqlRow)
    
    '20220801 - made this live
    'mainQry = "insert into " & STRCLIENT_CODE & ".dbo.Advantek_TIN (" & _
               "TIN, in_file, add_date ) " & _
              "select isnull([85_ssn_tin],space(0)), '" & inputFile & "', getdate() " & _
              "from " & STRCLIENT_CODE & ".[dbo].[inbound_edi_providers] where bli_key = '" & inbound_counter & "' "
    mainQry = "insert into " & STRCLIENT_CODE & ".dbo.Advantek_TIN (" & _
               "TIN, in_file, add_date ) " & _
              "select isnull(Tin,space(0)), '" & inputFile & "', getdate() " & _
              "from [dbo].[View_edi_providers_" & STRCLIENT_CODE & "]  "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
     
    'create a record set of inbound_edi_providers
    rsfiles.Open "" & STRCLIENT_CODE & ".dbo.inbound_edi_providers", shConn, adOpenStatic, adLockOptimistic
    'Set fs = CreateObject("Scripting.FileSystemObject")
    'Set objFS = fs.OpenTextFile(strFILE, ForWriting, True, 0)
    
    '20220801 - comment out dim
    'Dim inbound_counter As Integer
    inbound_counter = 0
    Do Until rsfiles.EOF
    inbound_counter = inbound_counter + 1
    
    SQLppo = "SELECT TIN from " & STRCLIENT_CODE & ".dbo.Advantek_TIN where TIN = '" & rsfiles![85_SSN_TIN] & "'  "
    checkret = ExecuteSQL(SQLppo, rscol, rsmodal)
    If checkret = 1 Then
    'Stop
    'we have a match, which means this is new, so we are going to wipe out the name,82_spec,82_NPI
    'bli_key is numbered 1,2,3,4,5,6,...,to number of claims.
    
    '20150902 - insert duplicate rec here:
    mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9, [85_NPI]) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], 'DUP', '', '', '', '', '', '', '', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, a.Effective_Date, a.Termination_Date,  " & _
    "a.PPO_Code, a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.ZP4_Zip4_FA, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, '', a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, '', a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9, a.[85_NPI] " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.bli_key = '" & inbound_counter & "' and len(ltrim(rtrim(a.[82_First]))) > 0 " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20150902 - end dup record entry
    
    '20150902 - comment out
    'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
               "set [82_last_org] = '', [82_first] = '', [82_middle] = '', [82_prefix] = '', [82_suffix] = '', prv_degree = '', spec_code = '', [82_npi] = '', bli_last_org = '' " & _
               "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.bli_key = '" & inbound_counter & "' "
    'x = ExecuteSQL2(mainQry, spErr, sqlRow)
    
'orig:
'    mainQry = "insert into " & STRCLIENT_CODE & ".dbo.Advantek_TIN " & _
'              "select isnull([85_ssn_tin],space(0)) from " & STRCLIENT_CODE & ".[dbo].[inbound_edi_providers] where bli_key = '" & inbound_counter & "' "
    mainQry = "insert into " & STRCLIENT_CODE & ".dbo.Advantek_TIN (" & _
               "TIN, in_file, add_date ) " & _
              "select isnull([85_ssn_tin],space(0)), '" & inputFile & "', getdate() " & _
              "from " & STRCLIENT_CODE & ".[dbo].[inbound_edi_providers] where bli_key = '" & inbound_counter & "' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
       
    'Stop
    End If
    rsfiles.MoveNext
    Loop
    rsfiles.Close
    
'Stop


End If
End Function
'20220728 - end



