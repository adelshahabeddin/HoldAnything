Attribute VB_Name = "mod_Secondary_EDI_Providers_manipulation"
Function PopulateSecondary()


   '20200924 - just like in "CreateBLI" we will declare iret (the x As Integer was already here)
   Dim iret, x As Integer
   Dim Y
   Dim SQL As String
   Dim rscol, rsmodal
   
   
   '20201013 - lets make this here, before we make our other 2 columns to be consistant with inbound_edi_providers
   
            '20201012 - again, no client should ever hit this.  Only WLT_testing has this
         '20201013 - shasta just hit it though...
         If UCase(flgFullTinInKey) = "Y" And flgNewRecsWithDifferentTinGetIdentityKey <> "" Then
         '4) we need to allow Secondary to have the same column
         SQL = "IF COL_LENGTH('" & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers', 'Standard_Run_of_the_Mill_Key') IS Not NULL " & _
             " BEGIN alter table " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers drop column Standard_Run_of_the_Mill_Key " & _
             " End "
         x = ExecuteSQL2(SQL, spErr, sqlRow)
         
         SQL = "IF COL_LENGTH('" & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers', 'Standard_Run_of_the_Mill_Key') IS NULL " & _
             " BEGIN alter table " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers add Standard_Run_of_the_Mill_Key varchar(35) " & _
             " End "
         x = ExecuteSQL2(SQL, spErr, sqlRow)
         '20200901 end
         End If
        '20200910 - end if
   
   '20201013 - end
   
   '20200924 - we want to create columns for BLI_Office_Key in inbound and secondary and create the key in inbound
   'we should make this flag driven
    'inbound
    SQL = "IF COL_LENGTH('" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers', 'BLI_Office_Key') IS Not NULL " & _
        " BEGIN alter table " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers drop column BLI_Office_Key " & _
        " End "
    x = ExecuteSQL2(SQL, spErr, sqlRow)
    
    SQL = "alter table " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers add BLI_Office_Key varchar(50) "
    x = ExecuteSQL2(SQL, spErr, sqlRow)
    
   'secondary
   SQL = "IF COL_LENGTH('" & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers', 'BLI_Office_Key') IS Not NULL " & _
        " BEGIN alter table " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers drop column BLI_Office_Key " & _
        " End "
    x = ExecuteSQL2(SQL, spErr, sqlRow)
    
    SQL = "alter table " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers add BLI_Office_Key varchar(50) "
    x = ExecuteSQL2(SQL, spErr, sqlRow)
   
   
   '20201006
      '20200924 - we want to create columns for BLI_Private_Key in inbound and secondary and create the key in inbound
   'we should make this flag driven
    'inbound
    SQL = "IF COL_LENGTH('" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers', 'BLI_Private_Key') IS Not NULL " & _
        " BEGIN alter table " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers drop column BLI_Private_Key " & _
        " End "
    x = ExecuteSQL2(SQL, spErr, sqlRow)
    
    SQL = "alter table " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers add BLI_Private_Key varchar(50) "
    x = ExecuteSQL2(SQL, spErr, sqlRow)
    
   'secondary
   SQL = "IF COL_LENGTH('" & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers', 'BLI_Private_Key') IS Not NULL " & _
        " BEGIN alter table " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers drop column BLI_Private_Key " & _
        " End "
    x = ExecuteSQL2(SQL, spErr, sqlRow)
    
    SQL = "alter table " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers add BLI_Private_Key varchar(50) "
    x = ExecuteSQL2(SQL, spErr, sqlRow)
   '20201006
   
   'we have our column created in inbound and secondary, so lets create the actual bli_office_key in inbound
   iret = ExecuteSP("Create_New_BLIFacilityNameKey" & "'" & strDB & "'", spErr)
   
   '20200924 - end
   
'20201013 - commenting this out moved it up top
'   '20200910 - dont need that column if we dont have the key
'    '20200901
'    '20200924 - we only need to do this if we are comparing against the old that didnt have full tin
'    'If UCase(flgFullTinInKey) = "Y" Then
'    '20201012 - again, no client should ever hit this.  Only WLT_testing has this
'    '20201013 - shasta just hit it though...
'    If UCase(flgFullTinInKey) = "Y" And flgNewRecsWithDifferentTinGetIdentityKey <> "" Then
'    '4) we need to allow Secondary to have the same column
'    SQL = "IF COL_LENGTH('" & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers', 'Standard_Run_of_the_Mill_Key') IS Not NULL " & _
'        " BEGIN alter table " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers drop column Standard_Run_of_the_Mill_Key " & _
'        " End "
'    x = ExecuteSQL2(SQL, spErr, sqlRow)
'
'    SQL = "IF COL_LENGTH('" & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers', 'Standard_Run_of_the_Mill_Key') IS NULL " & _
'        " BEGIN alter table " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers add Standard_Run_of_the_Mill_Key varchar(30) " & _
'        " End "
'    x = ExecuteSQL2(SQL, spErr, sqlRow)
'    '20200901 end
'    End If
'   '20200910 - end if
'20201013 - done commenting this out
    
   'Inserts Secondary_EDI_Providers records for the greatest BLI_Key
   'records from summarized Inbound_EDI_Providers (group by BLI_ID, PPO_Code,
   'Effective_Date, Termination_Date).  It also updates the Secondary_EDI_Providers
   'ZP4_Error _FA & ZP4_Errors columns from records in the Inbound_EDI_Providers (match on BLI_Key).
   
   'x = ExecuteSP("StoredProcedure" & "'" & strDB & "', '" & firstFlag & "'", '" & secondFlag & "'", spErr)
   
   '20220401 - we are now going to have to take both NPI flag into account
   'If flgEnhancedClient = "Y" Then
   If flgEnhancedClient = "Y" And flgExportBothNPIs = "Y" Then
       x = ExecuteSP("PopulateSecondary_Enhanced_v3" & "'" & strDB & "', '" & flgNewRecsWithDifferentTinGetIdentityKey & "' , '" & flgNewRecsWithDifferentNPIGetIdentityKey & "' , '" & flgNewRecsWithDifferentOfficeGetIdentityKey & "' , '" & flgExportBothNPIs & "'", spErr)
   ElseIf flgEnhancedClient = "Y" And flgExportBothNPIs = "N" Then
       x = ExecuteSP("PopulateSecondary_Enhanced_v2" & "'" & strDB & "', '" & flgNewRecsWithDifferentTinGetIdentityKey & "' , '" & flgNewRecsWithDifferentNPIGetIdentityKey & "' , '" & flgNewRecsWithDifferentOfficeGetIdentityKey & "'", spErr)
   Else
    x = ExecuteSP("PopulateSecondary" & "'" & strDB & "'", spErr)
   End If
    'x = ExecuteSP("PopulateSecondary_Enhanced_v1" & "'" & strDB & "'", spErr)
   'x = ExecuteSP("CompareandUpdateClient2_PARAGON_ignoreNPI " & "'" & strDB & "', '" & flgIgnoreNewNPIRelease & "'", spErr)
   'x = ExecuteSP("PopulateSecondary_Enhanced_v2" & "'" & strDB & "', '" & flgNewRecsWithDifferentTinGetIdentityKey & "' , '" & flgNewRecsWithDifferentNPIGetIdentityKey & "' , '" & flgNewRecsWithDifferentOfficeGetIdentityKey & "'", spErr)
    'Stop
    
    
   '20200910 - dont need that column if we dont have the key
    '20200924 - we only need to do this if we are comparing against the old that didnt have full tin
    'If UCase(flgFullTinInKey) = "Y" Then
    '20201012 - no one should hit this.  only WLT_Testing was going to hit this.
    If UCase(flgFullTinInKey) = "Y" And flgNewRecsWithDifferentTinGetIdentityKey <> "" Then
    '20200901
    '5) lets swap our bli_id and our Standard_Run_of_the_Mill_Key, giving us our standard key for PPO assignment.
    SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers " & _
        " SET " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.BLI_ID = " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.Standard_Run_of_the_Mill_Key,  " & _
        " " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.Standard_Run_of_the_Mill_Key = " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.BLI_ID "
    x = ExecuteSQL2(SQL, spErr, sqlRow)
    
    '20200901 end
    End If
   '20200910 - end if
    
    
    '20130523 - commenting out, dont see what this is used for.
    'SQL = "Update a set a.Number_Of_Claims_Secondary =(Select Count(BLI_Key)FROM " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers  group by In_File)"
    'SQL = SQL & " from SureHit.dbo.TBL_Claims_Count a, " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers b"
    'SQL = SQL & " Where a.Client_code = b.Client_code And a.[File_Name] = b.[In_File] "
    'x = ExecuteSQL2(SQL, spErr, sqlRow)

'20160614 20160603

'lets copy our errors too
'20160711 - commenting this out to avoid dups of our "REQ" errors in report.
'SQL = "Insert INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers " & _
      "Select * from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a Where a.BLI_Key = (Select max(BLI_Key) from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers  b where a.BLI_ID = b.BLI_ID and  a.PPO_Code=b.PPO_Code " & _
      "and a.Effective_Date= b.Effective_Date and a.Termination_Date=b.Termination_Date and a.err_type = b.err_type and a.err_resolution = '99' group by BLI_ID, PPO_Code, Effective_Date, Termination_Date, err_type, err_resolution)"
'Y = ExecuteSQL2(SQL, spErr, sqlRow)
'Stop
'20160614 20160603
'20160711 - end commenting out.

'20150114
'If UCase(STRCLIENT_CODE) = "ACS158" And (Left(Right(GS_8, 5), 3) = "224" Or Left(Right(GS_8, 5), 3) = "097") And flgPrePend_PRV = "" Then
'mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.secondary_edi_providers SET " & _
          "UPIN_Number = '', PPO_Code = '', original_ppo = '', " & _
          "effective_date = '20090101', termination_Date = '999999999', FA_Country = '' " & _
          "where (PPO_Code = 'BCN' or PPO_Code = 'BCB') "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'End If

'If UCase(spErr) Like "*DUPLICATE*" Then
'spErr = ""
'End If
'20150114

Call Compare_PPO_Routing_DB_Secondary

'20201014 - we didnt have our office key on these duplicated recs with additional ppos, so lets do that
SQL = "UPDATE s2 SET s2.bli_office_key = s1.bli_office_key from " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers s2 join " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers s1 on s2.pos = s1.pos where s2.bli_office_key is null and s1.bli_office_key is not null "
    x = ExecuteSQL2(SQL, spErr, sqlRow)
'20201014 - end

'20200901
'6) - we've done our network routing, so now lets set our bli_id back to the full key
'20200901

   '20200910 - dont need that column if we dont have the key
        '20200924 - we only need to do this if we are comparing against the old that didnt have full tin
    'If UCase(flgFullTinInKey) = "Y" Then
    '20201012 - no clients should ever hit this.  only wlt_testing hit this
    If UCase(flgFullTinInKey) = "Y" And flgNewRecsWithDifferentTinGetIdentityKey <> "" Then
    
'20200903
SQL = "UPDATE s2 SET s2.Standard_Run_of_the_Mill_Key = s1.Standard_Run_of_the_Mill_Key from " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers s2 join " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers s1 on s2.pos = s1.pos where s2.Standard_Run_of_the_Mill_Key is null and s1.Standard_Run_of_the_Mill_Key is not null "

    x = ExecuteSQL2(SQL, spErr, sqlRow)
'20200903 - end

    '5) lets set our bli_id and our Standard_Run_of_the_Mill_Key back to what they should be since we are done with network assignment.
    SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers " & _
        " SET " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.BLI_ID = " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.Standard_Run_of_the_Mill_Key,  " & _
        " " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.Standard_Run_of_the_Mill_Key = " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.BLI_ID "
    x = ExecuteSQL2(SQL, spErr, sqlRow)
    
    '20200901 end
'20200901 - end
End If
'20200910 - end


'check stuff
SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.Chekka SET Seccy=1 FROM " & STRCLIENT_CODE & ".dbo.Chekka JOIN " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers ON " & _
        "" & STRCLIENT_CODE & ".dbo.Chekka.BLI_Key = " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.BLI_Key AND " & _
        "" & STRCLIENT_CODE & ".dbo.Chekka.In_File = " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.In_File "
Y = ExecuteSQL2(SQL, spErr, sqlRow)

'20140113 - set our temp place back to null
SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.SECONDARY_EDI_PROVIDERS SET " & STRCLIENT_CODE & ".dbo.SECONDARY_EDI_PROVIDERS.LOOKUP_RESULT = null "
Y = ExecuteSQL2(SQL, spErr, sqlRow)
'20140113 - end

SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.Chekka SET Seccy=0 FROM " & STRCLIENT_CODE & ".dbo.Chekka LEFT JOIN " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers ON " & _
        "" & STRCLIENT_CODE & ".dbo.Chekka.BLI_Key = " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.BLI_Key WHERE " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.BLI_Key IS NULL AND " & _
        "" & STRCLIENT_CODE & ".dbo.Chekka.In_File = " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.In_File "
Y = ExecuteSQL2(SQL, spErr, sqlRow)

'DJS - 20090603 - I was going to put this here, but we can do it later, closer to the
'
'      rest of the PPO Acronym matching.  By doing our PPO cross reference now,
'      we get to specify the eff date and it will get recorded
'      into the tables and the export will be correct.  If we need to move it back here,
'      do a search for 20090603 or "frmPPO_sec.Show 1"
'
'end DJS - 20090603

'DJS - 20090520 - add logic to update key in secondary based on PPO x-ref

'20210910 - we will not do this part for CCM
If flgClientIndependent = "Y" And UCase(STRCLIENT_CODE) <> "CCM070" Then
'DJS - 20090821 - had to add client check - DUH! -
'otherwise it could be looking at another client cross ref
'and say oh this is blank.  That'd be wrong.
SQL = "UPDATE i SET i.BLI_ID= STUFF(i.BLI_ID,1,1,'I')  " & _
        "from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers i JOIN ppo_xref s ON " & _
        "i.ppo_code = s.inbound_ppo_code " & _
        "WHERE s.outbound_ppo_code is null or s.outbound_ppo_code in ('', ' ')" & _
        "and s.Orig_HCP04 = 'Y' and s.client_code = i.client_code"
x = ExecuteSQL2(SQL, spErr, sqlRow)

SQL = "UPDATE i SET i.BLI_ID= STUFF(i.BLI_ID,1,1,'I')  " & _
        "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers i JOIN ppo_xref s ON " & _
        "i.ppo_code = s.inbound_ppo_code " & _
        "WHERE s.outbound_ppo_code is null or s.outbound_ppo_code in ('', ' ')" & _
        "and s.Orig_HCP04 = 'Y' and s.client_code = i.client_code"
x = ExecuteSQL2(SQL, spErr, sqlRow)

End If

'20210910 - lets do something for CCM specifically, ew dont care if we are keeping the HCP04 or not, if its blank/nonpar we want the I logic
If UCase(STRCLIENT_CODE) = "CCM070" Then
'removing " and s.Orig_HCP04 = 'Y' "
'DJS - 20090821 - had to add client check - DUH! -
'otherwise it could be looking at another client cross ref
'and say oh this is blank.  That'd be wrong.
SQL = "UPDATE i SET i.BLI_ID= STUFF(i.BLI_ID,1,1,'I')  " & _
        "from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers i JOIN ppo_xref s ON " & _
        "i.ppo_code = s.inbound_ppo_code " & _
        "WHERE s.outbound_ppo_code is null or s.outbound_ppo_code in ('', ' ') " & _
        "and s.client_code = i.client_code"
x = ExecuteSQL2(SQL, spErr, sqlRow)

SQL = "UPDATE i SET i.BLI_ID= STUFF(i.BLI_ID,1,1,'I')  " & _
        "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers i JOIN ppo_xref s ON " & _
        "i.ppo_code = s.inbound_ppo_code " & _
        "WHERE s.outbound_ppo_code is null or s.outbound_ppo_code in ('', ' ') " & _
        "and s.client_code = i.client_code"
x = ExecuteSQL2(SQL, spErr, sqlRow)

End If
'20210910 - end


'end 20090520 logic

PopulateSecondary_Exit:
    Screen.MousePointer = vbDefault
    Exit Function

PopulateSecondary_Error:
    x = Error_Message("Populate Secondary Failed")
    GoTo PopulateSecondary_Exit

End Function
Function Compare_PPO_Routing_DB_Secondary()
Dim mainQry As String

Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset

'20131227 - going to do NCAS the right way.
If UCase(flgPPO_Routing) = "PPO_FEE_SCHED_FAC" Then

'20190118 - need ADV142 call as well

'20190123 - moved to the bottom of this if statement
'20190121
'Stop
'20190203 - made this call live tonight
Call Prof_External_ADV142
'Stop
'20190118 - end

'20180413 - this is doing a match on BLI_ID = BLI-ID to do the match. 170, 172, 027
'         - next we do tin and last name and first name and address match
'         -

'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

'20190424 - deleted all the CFC calls that were here per NCASs request

End If

If UCase(flgPPO_Routing) = "PPO_FEE_SCHED_DENT" Then
    Call Dental_External
    '20140721 - new call to Dental_External_Fee_Sched_Xref
    Call Dental_External_Fee_Sched_Xref_CFD
    Call Dental_External_Fee_Sched_Xref
    Call External_142_CFD_Spec_Xref
    Call External_142_DMX_Spec_Xref
End If

If UCase(flgPPO_Routing) = "PPO_FEE_SCHED_PROF" Then

'20190118 - need ADV142 call as well
'20190121
'Stop
'20190203 - made this call live tonight
Call Prof_External_ADV142
'Stop
'20190118 - end

    Call Prof_External
    
'20190118 - need ADV142 call as well
'20190121
'Stop
'Call Prof_External_ADV142
'Stop
'20190118 - end
        
    '20190424 - we are commenting this out - comment out all CFC lookups per NCAS
'Call External_142_CFC_Spec_Xref
    Call External_142_LFB_Spec_Xref
End If

'    If Len(LTrim(RTrim(flgPPO_Routing))) > 1 Then

'    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
'    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
'    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
'    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
'    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
'    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
'    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.Spec_Code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, a.Effective_Date, " & _
'    "a.Termination_Date, " & STRCLIENT_CODE & ".dbo." & flgPPO_Routing & ".PPO_Code, a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
'    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
'    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
'    "a.NPI, a.PPO_Plan, a.pricing, a.panel," & flgPPO_Routing & ".Fee_Schedule, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
'    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
'    "From " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers a join " & STRCLIENT_CODE & ".dbo." & flgPPO_Routing & " on a.[85_SSN_TIN] = " & STRCLIENT_CODE & ".dbo." & flgPPO_Routing & ".Tax_ID"
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)

'mainQry = "delete from " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers from " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers join NCAS142.dbo." & flgPPO_Routing & " on Secondary_EDI_Providers.[85_SSN_TIN] = " & STRCLIENT_CODE & ".dbo." & flgPPO_Routing & ".Tax_ID and " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers.PPO_Code = 'NonPar'"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'    End If

'
'Stop
'mainQry = "delete from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers " & _
          "where " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.PPO_Code = 'NonPar' and " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.[bli_key] in ( " & _
          "select bli_key from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers where " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.ppo_code <> 'NonPar' ) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)

End Function
Function Compare_PPO_Routing_DB_Secondary_before_20190424()
Dim mainQry As String

Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset

'20131227 - going to do NCAS the right way.
If UCase(flgPPO_Routing) = "PPO_FEE_SCHED_FAC" Then

'20190118 - need ADV142 call as well

'20190123 - moved to the bottom of this if statement
'20190121
'Stop
'20190203 - made this call live tonight
Call Prof_External_ADV142
'Stop
'20190118 - end

'20180413 - this is doing a match on BLI_ID = BLI-ID to do the match. 170, 172, 027
'         - next we do tin and last name and first name and address match
'         -

'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

'20130815 - BLI = bli id
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Grandslam_CFC_Conn

'20180503 - we dont want this anymore, we would rather just have a view created
'If GOVTIN.State = adStateOpen Then GOVTIN.Close
'mainQry = "select distinct BLI_ID from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers "
'GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
''GOVTIN gives us the NPI number of the data in inbound

'20180503
mainQry = "drop VIEW [dbo].[View_secondary_edi_providers_" & STRCLIENT_CODE & "]"
x = ExecuteSQL2(mainQry, spErr, sqlRow)
If spErr Like "*Cannot drop*" Then spErr = ""

shConn.Execute "CREATE VIEW [dbo].[View_secondary_edi_providers_" & STRCLIENT_CODE & "] AS " & _
               "select * from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers where FA_Country <> 'Added' and bli_key in ( " & _
               "select min(bli_key) " & _
               "From " & STRCLIENT_CODE & ".dbo.secondary_edi_providers where Upper(FA_Country) <> 'ADDED' " & _
               "group by bli_id) "
               
'20180503 - need need the BLI_ID of the recs from our view
If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct BLI_ID from [View_secondary_edi_providers_" & STRCLIENT_CODE & "] "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 CFC.dbo.All_Providers.[prv_spec1], " & _
          "CFC.dbo.All_Providers.[prv_eff_date], " & _
          "CFC.dbo.All_Providers.[prv_trm_date], " & _
          "CFC.dbo.All_Providers.[prv_ppo] " & _
          "from CFC.dbo.All_Providers " & _
          "where CFC.dbo.All_Providers.prv_prov_id = '" & GOVTIN(0) & "' " & _
          "and CFC.dbo.All_Providers.[prv_ppo] in ('170') " & _
          "order by CFC.dbo.All_Providers.[prv_trm_date], CFC.dbo.All_Providers.[prv_eff_date]"

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then
'20190123 - setting a.Sched to '', came after a.panel
    '20180503 - using the view now
    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '" & GOV_Values(3) & "', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,'', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "from [View_secondary_edi_providers_" & STRCLIENT_CODE & "] a where a.[bli_id] = '" & GOVTIN(0) & "' " & _
    "  "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20180503 - commenting out, we are doing it off the view now
'    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '" & GOV_Values(3) & "', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,a.Sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers a where a.[bli_id] = '" & GOVTIN(0) & "' " & _
    "  "
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20180503 - end comment out

'    "From " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers a join " & STRCLIENT_CODE & ".dbo." & flgPPO_Routing & " on a.[85_SSN_TIN] = " & STRCLIENT_CODE & ".dbo." & flgPPO_Routing & ".Tax_ID"

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & _
          " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & _
          " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
          " where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_id] = '" & GOVTIN(0) & "' " & _
          " and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & _
          " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20130815 - end BLI = bli id

'20140113 start 172
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Grandslam_CFC_Conn

'20180503 - we still have our view, so we will just get a new rs from that
If GOVTIN.State = adStateOpen Then GOVTIN.Close
'mainQry = "select distinct BLI_ID from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers "
mainQry = "select distinct BLI_ID from [View_secondary_edi_providers_" & STRCLIENT_CODE & "] "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 CFC.dbo.All_Providers.[prv_spec1], " & _
          "CFC.dbo.All_Providers.[prv_eff_date], " & _
          "CFC.dbo.All_Providers.[prv_trm_date], " & _
          "CFC.dbo.All_Providers.[prv_ppo] " & _
          "from CFC.dbo.All_Providers " & _
          "where CFC.dbo.All_Providers.prv_prov_id = '" & GOVTIN(0) & "' " & _
          "and CFC.dbo.All_Providers.[prv_ppo] in ('172') " & _
          "order by CFC.dbo.All_Providers.[prv_trm_date], CFC.dbo.All_Providers.[prv_eff_date]"

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'20190123 - setting a.Sched to '', came after a.panel
    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '" & GOV_Values(3) & "', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,'', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "from [View_secondary_edi_providers_" & STRCLIENT_CODE & "] a where a.[bli_id] = '" & GOVTIN(0) & "' " & _
    "  "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)


'20180503 - comment this out b/c we are going to update from our record set
'    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '" & GOV_Values(3) & "', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,a.Sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers a where a.[bli_id] = '" & GOVTIN(0) & "' " & _
    "  "
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20180503 - done commenting

'    "From " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers a join " & STRCLIENT_CODE & ".dbo." & flgPPO_Routing & " on a.[85_SSN_TIN] = " & STRCLIENT_CODE & ".dbo." & flgPPO_Routing & ".Tax_ID"

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & _
          " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & _
          " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
          " where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_id] = '" & GOVTIN(0) & "' " & _
          " and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & _
          " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20140113 end 172

'20140114 - 027 - start
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Grandslam_CFC_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
'mainQry = "select distinct BLI_ID from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers "
'20180503 - we still have our recordset, and we will use that to get our distint BLI_ID
mainQry = "select distinct BLI_ID from [View_secondary_edi_providers_" & STRCLIENT_CODE & "] "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 CFC.dbo.All_Providers.[prv_spec1], " & _
          "CFC.dbo.All_Providers.[prv_eff_date], " & _
          "CFC.dbo.All_Providers.[prv_trm_date], " & _
          "CFC.dbo.All_Providers.[prv_ppo] " & _
          "from CFC.dbo.All_Providers " & _
          "where CFC.dbo.All_Providers.prv_prov_id = '" & GOVTIN(0) & "' " & _
          "and CFC.dbo.All_Providers.[prv_ppo] in ('027') " & _
          "order by CFC.dbo.All_Providers.[prv_trm_date], CFC.dbo.All_Providers.[prv_eff_date]"

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'20190123 - setting a.Sched to '', came after a.panel
'20180503 - we are using our view to select from.
mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '" & GOV_Values(3) & "', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,'', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "from [View_secondary_edi_providers_" & STRCLIENT_CODE & "] a where a.[bli_id] = '" & GOVTIN(0) & "' " & _
    "  "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20180503 - comment out, we are using our recordset
'    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '" & GOV_Values(3) & "', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,a.Sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers a where a.[bli_id] = '" & GOVTIN(0) & "' " & _
    "  "
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20180503 - end comment out

'    "From " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers a join " & STRCLIENT_CODE & ".dbo." & flgPPO_Routing & " on a.[85_SSN_TIN] = " & STRCLIENT_CODE & ".dbo." & flgPPO_Routing & ".Tax_ID"

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & _
          " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & _
          " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
          " where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_id] = '" & GOVTIN(0) & "' " & _
          " and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & _
          " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20140114 - 027 - end

'20130815 - Tin, first, last, Addr1
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Grandslam_CFC_Conn

'20180503 - we still have our recordset, so we will pull from that instead
If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "[82_lAST_ORG], " & _
          "[82_FIRST], " & _
          "[spec_code], " & _
          "[ZP4_Addr1] " & _
          "from [View_secondary_edi_providers_" & STRCLIENT_CODE & "] " & _
          "where len(ltrim(rtrim([View_secondary_edi_providers_" & STRCLIENT_CODE & "].[82_FIRST]))) > 0 "
'20180503 - commented out
'mainQry = "select distinct [85_SSN_TIN], " & _
          "secondary_edi_providers.[82_lAST_ORG], " & _
          "secondary_edi_providers.[82_FIRST], " & _
          "secondary_edi_providers.[spec_code], " & _
          "secondary_edi_providers.[ZP4_Addr1] " & _
          "from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers " & _
          "where len(ltrim(rtrim(secondary_edi_providers.[82_FIRST]))) > 0 "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 CFC.dbo.All_Providers.[prv_spec1], " & _
          "CFC.dbo.All_Providers.[prv_eff_date], " & _
          "CFC.dbo.All_Providers.[prv_trm_date], " & _
          "CFC.dbo.All_Providers.[prv_ppo] " & _
          "from CFC.dbo.All_Providers " & _
          "where CFC.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "CFC.dbo.All_Providers.[prv_last_name] = '" & GOVTIN(1) & "' and " & _
          "CFC.dbo.All_Providers.[prv_first_name] = '" & GOVTIN(2) & "' and " & _
          "CFC.dbo.All_Providers.[prv_addr1] = '" & GOVTIN(3) & "' and " & _
          "CFC.dbo.All_Providers.[prv_ppo] in ('170') " & _
          "order by CFC.dbo.All_Providers.[prv_trm_date], CFC.dbo.All_Providers.[prv_eff_date]"

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = PHC027.dbo.All_Providers.[prv_spec1] " & _
'20180503 - we are using our view
'20190123 - setting a.Sched to '', came after a.panel
    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '" & GOV_Values(3) & "', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,'', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    " from [View_secondary_edi_providers_" & STRCLIENT_CODE & "] a where a.[85_SSN_Tin] = '" & GOVTIN(0) & "' and " & _
    " a.[82_last_org] = '" & GOVTIN(1) & "' and " & _
    " a.[82_first] = '" & GOVTIN(2) & "' " & _
    " and a.zp4_addr1 =  '" & GOVTIN(3) & "' "

'20180503 - comment out, using our view
'    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '" & GOV_Values(3) & "', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,a.Sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    " from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers a where a.[85_SSN_Tin] = '" & GOVTIN(0) & "' and " & _
    " a.[82_last_org] = '" & GOVTIN(1) & "' and " & _
    " a.[82_first] = '" & GOVTIN(2) & "' " & _
    " and a.zp4_addr1 =  '" & GOVTIN(3) & "' "
'20180503 - end comment out
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
"Left(inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
"left(inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
"left(inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(3) & "' AND " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
'          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_id] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20130815 - Tin, first, last, Addr1

'20140113 - start 172
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Grandslam_CFC_Conn

'20180503 - we still have our view, so we will use that
If GOVTIN.State = adStateOpen Then GOVTIN.Close
'mainQry = "select distinct [85_SSN_TIN], " & _
          "secondary_edi_providers.[82_lAST_ORG], " & _
          "secondary_edi_providers.[82_FIRST], " & _
          "secondary_edi_providers.[spec_code], " & _
          "secondary_edi_providers.[ZP4_Addr1] " & _
          "from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers " & _
          "where len(ltrim(rtrim(secondary_edi_providers.[82_FIRST]))) > 0 "
mainQry = "select distinct [85_SSN_TIN], " & _
          "[82_lAST_ORG], " & _
          "[82_FIRST], " & _
          "[spec_code], " & _
          "[ZP4_Addr1] " & _
          "from [View_secondary_edi_providers_" & STRCLIENT_CODE & "] " & _
          "where len(ltrim(rtrim([View_secondary_edi_providers_" & STRCLIENT_CODE & "].[82_FIRST]))) > 0 "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 CFC.dbo.All_Providers.[prv_spec1], " & _
          "CFC.dbo.All_Providers.[prv_eff_date], " & _
          "CFC.dbo.All_Providers.[prv_trm_date], " & _
          "CFC.dbo.All_Providers.[prv_ppo] " & _
          "from CFC.dbo.All_Providers " & _
          "where CFC.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "CFC.dbo.All_Providers.[prv_last_name] = '" & GOVTIN(1) & "' and " & _
          "CFC.dbo.All_Providers.[prv_first_name] = '" & GOVTIN(2) & "' and " & _
          "CFC.dbo.All_Providers.[prv_addr1] = '" & GOVTIN(3) & "' and " & _
          "CFC.dbo.All_Providers.[prv_ppo] in ('172') " & _
          "order by CFC.dbo.All_Providers.[prv_trm_date], CFC.dbo.All_Providers.[prv_eff_date]"

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = PHC027.dbo.All_Providers.[prv_spec1] " & _
'20180503 - lets use our view:
'20190123 - setting a.Sched to '', came after a.panel
mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '" & GOV_Values(3) & "', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,'', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    " from [View_secondary_edi_providers_" & STRCLIENT_CODE & "] a where a.[85_SSN_Tin] = '" & GOVTIN(0) & "' and " & _
    " a.[82_last_org] = '" & GOVTIN(1) & "' and " & _
    " a.[82_first] = '" & GOVTIN(2) & "' " & _
    " and a.zp4_addr1 =  '" & GOVTIN(3) & "' "

'20180503 - we will use the view instead
'    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '" & GOV_Values(3) & "', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,a.Sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    " from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers a where a.[85_SSN_Tin] = '" & GOVTIN(0) & "' and " & _
    " a.[82_last_org] = '" & GOVTIN(1) & "' and " & _
    " a.[82_first] = '" & GOVTIN(2) & "' " & _
    " and a.zp4_addr1 =  '" & GOVTIN(3) & "' "
'20180503 - done commenting

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
"Left(inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
"left(inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
"left(inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(3) & "' AND " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
'          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_id] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20140113 - end 172

'20140114 - 027 - start
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Grandslam_CFC_Conn

'20180509 - we have a view, lets continue to use that
If GOVTIN.State = adStateOpen Then GOVTIN.Close
'mainQry = "select distinct [85_SSN_TIN], " & _
          "secondary_edi_providers.[82_lAST_ORG], " & _
          "secondary_edi_providers.[82_FIRST], " & _
          "secondary_edi_providers.[spec_code], " & _
          "secondary_edi_providers.[ZP4_Addr1] " & _
          "from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers " & _
          "where len(ltrim(rtrim(secondary_edi_providers.[82_FIRST]))) > 0 "
mainQry = "select distinct a.[85_SSN_TIN], " & _
          "a.[82_lAST_ORG], " & _
          "a.[82_FIRST], " & _
          "a.[spec_code], " & _
          "a.[ZP4_Addr1] " & _
          "from [View_secondary_edi_providers_" & STRCLIENT_CODE & "] a " & _
          "where len(ltrim(rtrim(a.[82_FIRST]))) > 0 "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 CFC.dbo.All_Providers.[prv_spec1], " & _
          "CFC.dbo.All_Providers.[prv_eff_date], " & _
          "CFC.dbo.All_Providers.[prv_trm_date], " & _
          "CFC.dbo.All_Providers.[prv_ppo] " & _
          "from CFC.dbo.All_Providers " & _
          "where CFC.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "CFC.dbo.All_Providers.[prv_last_name] = '" & GOVTIN(1) & "' and " & _
          "CFC.dbo.All_Providers.[prv_first_name] = '" & GOVTIN(2) & "' and " & _
          "CFC.dbo.All_Providers.[prv_addr1] = '" & GOVTIN(3) & "' and " & _
          "CFC.dbo.All_Providers.[prv_ppo] in ('027') " & _
          "order by CFC.dbo.All_Providers.[prv_trm_date], CFC.dbo.All_Providers.[prv_eff_date]"

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = PHC027.dbo.All_Providers.[prv_spec1] " & _
'20190123 - setting a.Sched to '', came after a.panel
'20180509 - we have a view, lets use that
    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '" & GOV_Values(3) & "', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,'', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    " from [View_secondary_edi_providers_" & STRCLIENT_CODE & "] a where a.[85_SSN_Tin] = '" & GOVTIN(0) & "' and " & _
    " a.[82_last_org] = '" & GOVTIN(1) & "' and " & _
    " a.[82_first] = '" & GOVTIN(2) & "' " & _
    " and a.zp4_addr1 =  '" & GOVTIN(3) & "' "

'    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '" & GOV_Values(3) & "', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,a.Sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    " from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers a where a.[85_SSN_Tin] = '" & GOVTIN(0) & "' and " & _
    " a.[82_last_org] = '" & GOVTIN(1) & "' and " & _
    " a.[82_first] = '" & GOVTIN(2) & "' " & _
    " and a.zp4_addr1 =  '" & GOVTIN(3) & "' "

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
"Left(inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
"left(inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
"left(inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(3) & "' AND " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
'          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_id] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20140114 - 027 - end
'20130815 - Tin, last, first, Addr1_FA
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Grandslam_CFC_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
'20180509 - we have a view, lets use that ' [View_secondary_edi_providers_" & STRCLIENT_CODE & "]
mainQry = "select distinct a.[85_SSN_TIN], " & _
          "a.[85_lAST_ORG], " & _
          "a.[ZP4_Addr1] " & _
          "from [View_secondary_edi_providers_" & STRCLIENT_CODE & "] a where " & _
          "len(ltrim(rtrim(a.[82_FIRST]))) = 0 "

'mainQry = "select distinct [85_SSN_TIN], " & _
          "secondary_edi_providers.[85_lAST_ORG], " & _
          "secondary_edi_providers.[ZP4_Addr1] " & _
          "from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers where " & _
          "len(ltrim(rtrim(secondary_edi_providers.[82_FIRST]))) = 0 "
          GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 CFC.dbo.All_Providers.[prv_spec1], " & _
          "CFC.dbo.All_Providers.[prv_eff_date], " & _
          "CFC.dbo.All_Providers.[prv_trm_date], " & _
          "CFC.dbo.All_Providers.[prv_ppo] " & _
          "from CFC.dbo.All_Providers " & _
          "where CFC.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "CFC.dbo.All_Providers.[prv_fac/off_name] = '" & GOVTIN(1) & "' and " & _
          "CFC.dbo.All_Providers.[prv_addr1] = '" & GOVTIN(2) & "' " & _
          "and (len(CFC.dbo.All_Providers.[prv_first_name]) = 0 or CFC.dbo.All_Providers.[prv_first_name] is null) " & _
          "and CFC.dbo.All_Providers.[prv_ppo] in ('170') " & _
          "order by CFC.dbo.All_Providers.[prv_trm_date], CFC.dbo.All_Providers.[prv_eff_date]"

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = PHC027.dbo.All_Providers.[prv_spec1] " & _

'20180509 - we have a view, lets use that [View_secondary_edi_providers_" & STRCLIENT_CODE & "]
'20190123 - setting a.Sched to '', came after a.panel
mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '" & GOV_Values(3) & "', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,'', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    " from [View_secondary_edi_providers_" & STRCLIENT_CODE & "] a where a.[85_SSN_Tin] = '" & GOVTIN(0) & "' and " & _
    " a.[85_last_org] = '" & GOVTIN(1) & "' " & _
    " and a.zp4_addr1= '" & GOVTIN(2) & "' " & _
    "and len(ltrim(rtrim(a.[82_first]))) = 0 "

'mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '" & GOV_Values(3) & "', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,a.Sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    " from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers a where a.[85_SSN_Tin] = '" & GOVTIN(0) & "' and " & _
    " a.[85_last_org] = '" & GOVTIN(1) & "' " & _
    " and a.zp4_addr1= '" & GOVTIN(2) & "' " & _
    "and len(ltrim(rtrim(a.[82_first]))) = 0 "

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
"Left(inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
"left(inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
"left(inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(3) & "' AND " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If

GOVTIN.MoveNext
Wend
'20130815 - end Tin, last, first, Addr1_FA

'20140113 - start 172

If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Grandslam_CFC_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
'20180509 - we have a view, lets use that [View_secondary_edi_providers_" & STRCLIENT_CODE & "]
mainQry = "select distinct a.[85_SSN_TIN], " & _
          "a.[85_lAST_ORG], " & _
          "a.[ZP4_Addr1] " & _
          "from [View_secondary_edi_providers_" & STRCLIENT_CODE & "] a where " & _
          "len(ltrim(rtrim(a.[82_FIRST]))) = 0 "
'mainQry = "select distinct [85_SSN_TIN], " & _
          "secondary_edi_providers.[85_lAST_ORG], " & _
          "secondary_edi_providers.[ZP4_Addr1] " & _
          "from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers where " & _
          "len(ltrim(rtrim(secondary_edi_providers.[82_FIRST]))) = 0 "
          GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 CFC.dbo.All_Providers.[prv_spec1], " & _
          "CFC.dbo.All_Providers.[prv_eff_date], " & _
          "CFC.dbo.All_Providers.[prv_trm_date], " & _
          "CFC.dbo.All_Providers.[prv_ppo] " & _
          "from CFC.dbo.All_Providers " & _
          "where CFC.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "CFC.dbo.All_Providers.[prv_fac/off_name] = '" & GOVTIN(1) & "' and " & _
          "CFC.dbo.All_Providers.[prv_addr1] = '" & GOVTIN(2) & "' " & _
          "and (len(CFC.dbo.All_Providers.[prv_first_name]) = 0 or CFC.dbo.All_Providers.[prv_first_name] is null) " & _
          "and CFC.dbo.All_Providers.[prv_ppo] in ('172') " & _
          "order by CFC.dbo.All_Providers.[prv_trm_date], CFC.dbo.All_Providers.[prv_eff_date]"

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = PHC027.dbo.All_Providers.[prv_spec1] " & _

'20190123 - setting a.Sched to '', came after a.panel
'20180509 - we have a view, lets use that  [View_secondary_edi_providers_" & STRCLIENT_CODE & "]
mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '" & GOV_Values(3) & "', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,'', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    " from [View_secondary_edi_providers_" & STRCLIENT_CODE & "] a where a.[85_SSN_Tin] = '" & GOVTIN(0) & "' and " & _
    " a.[85_last_org] = '" & GOVTIN(1) & "' " & _
    " and a.zp4_addr1= '" & GOVTIN(2) & "' " & _
    "and len(ltrim(rtrim(a.[82_first]))) = 0 "
'mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '" & GOV_Values(3) & "', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,a.Sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    " from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers a where a.[85_SSN_Tin] = '" & GOVTIN(0) & "' and " & _
    " a.[85_last_org] = '" & GOVTIN(1) & "' " & _
    " and a.zp4_addr1= '" & GOVTIN(2) & "' " & _
    "and len(ltrim(rtrim(a.[82_first]))) = 0 "

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
"Left(inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
"left(inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
"left(inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(3) & "' AND " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If

GOVTIN.MoveNext
Wend

'20140113 - end 172

'20140114 - start - 027
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Grandslam_CFC_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
'20180509 - we have a view, lets use that  [View_secondary_edi_providers_" & STRCLIENT_CODE & "]
mainQry = "select distinct a.[85_SSN_TIN], " & _
          "a.[85_lAST_ORG], " & _
          "a.[ZP4_Addr1] " & _
          "from [View_secondary_edi_providers_" & STRCLIENT_CODE & "] a where " & _
          "len(ltrim(rtrim(a.[82_FIRST]))) = 0 "

'mainQry = "select distinct [85_SSN_TIN], " & _
          "secondary_edi_providers.[85_lAST_ORG], " & _
          "secondary_edi_providers.[ZP4_Addr1] " & _
          "from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers where " & _
          "len(ltrim(rtrim(secondary_edi_providers.[82_FIRST]))) = 0 "
          GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 CFC.dbo.All_Providers.[prv_spec1], " & _
          "CFC.dbo.All_Providers.[prv_eff_date], " & _
          "CFC.dbo.All_Providers.[prv_trm_date], " & _
          "CFC.dbo.All_Providers.[prv_ppo] " & _
          "from CFC.dbo.All_Providers " & _
          "where CFC.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "CFC.dbo.All_Providers.[prv_fac/off_name] = '" & GOVTIN(1) & "' and " & _
          "CFC.dbo.All_Providers.[prv_addr1] = '" & GOVTIN(2) & "' " & _
          "and (len(CFC.dbo.All_Providers.[prv_first_name]) = 0 or CFC.dbo.All_Providers.[prv_first_name] is null) " & _
          "and CFC.dbo.All_Providers.[prv_ppo] in ('027') " & _
          "order by CFC.dbo.All_Providers.[prv_trm_date], CFC.dbo.All_Providers.[prv_eff_date]"

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = PHC027.dbo.All_Providers.[prv_spec1] " & _
'20190123 - setting a.Sched to '', came after a.panel
'20180509 - we have a view, lets use that  [View_secondary_edi_providers_" & STRCLIENT_CODE & "]
mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '" & GOV_Values(3) & "', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,'', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    " from [View_secondary_edi_providers_" & STRCLIENT_CODE & "] a where a.[85_SSN_Tin] = '" & GOVTIN(0) & "' and " & _
    " a.[85_last_org] = '" & GOVTIN(1) & "' " & _
    " and a.zp4_addr1= '" & GOVTIN(2) & "' " & _
    "and len(ltrim(rtrim(a.[82_first]))) = 0 "
'mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '" & GOV_Values(3) & "', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,a.Sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    " from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers a where a.[85_SSN_Tin] = '" & GOVTIN(0) & "' and " & _
    " a.[85_last_org] = '" & GOVTIN(1) & "' " & _
    " and a.zp4_addr1= '" & GOVTIN(2) & "' " & _
    "and len(ltrim(rtrim(a.[82_first]))) = 0 "

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
"Left(inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
"left(inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
"left(inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(3) & "' AND " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If

GOVTIN.MoveNext
Wend
'20140114 - end - 027

'20140102
'mainQry = "delete from " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers from " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers join NCAS142.dbo." & flgPPO_Routing & " on Secondary_EDI_Providers.[85_SSN_TIN] = " & STRCLIENT_CODE & ".dbo." & flgPPO_Routing & ".Tax_ID and " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers.PPO_Code = 'NonPar'"
'If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
'Call Grandslam_CFC_Conn
'mainQry = "delete from " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers from " & _
'          " " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers join NCAS142.dbo." & flgPPO_Routing & " on Secondary_EDI_Providers.[85_SSN_TIN] = " & STRCLIENT_CODE & ".dbo." & flgPPO_Routing & ".Tax_ID and " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers.PPO_Code = 'NonPar'"

'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20140102

'20140110 - need to hit the table_specialty to get spec_convert_spec where the spec_ppo_code = CFC and
'secondary ppo = 170, 172


'20190121
'Stop
'Call Prof_External_ADV142
'Stop
'20190118 - end

'20180509 - didnt change anything in this function, we should be ok
'20190424 - we are commenting this out - comment out all CFC lookups per NCAS
'Call External_142_CFC_Spec_Xref

'20140110 - end

End If

If UCase(flgPPO_Routing) = "PPO_FEE_SCHED_DENT" Then
    Call Dental_External
    '20140721 - new call to Dental_External_Fee_Sched_Xref
    Call Dental_External_Fee_Sched_Xref_CFD
    Call Dental_External_Fee_Sched_Xref
    Call External_142_CFD_Spec_Xref
    Call External_142_DMX_Spec_Xref
End If

If UCase(flgPPO_Routing) = "PPO_FEE_SCHED_PROF" Then

'20190118 - need ADV142 call as well
'20190121
'Stop
'20190203 - made this call live tonight
Call Prof_External_ADV142
'Stop
'20190118 - end

    Call Prof_External
    
'20190118 - need ADV142 call as well
'20190121
'Stop
'Call Prof_External_ADV142
'Stop
'20190118 - end
        
    '20190424 - we are commenting this out - comment out all CFC lookups per NCAS
'Call External_142_CFC_Spec_Xref
    Call External_142_LFB_Spec_Xref
End If

'    If Len(LTrim(RTrim(flgPPO_Routing))) > 1 Then

'    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
'    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
'    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
'    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
'    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
'    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
'    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.Spec_Code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, a.Effective_Date, " & _
'    "a.Termination_Date, " & STRCLIENT_CODE & ".dbo." & flgPPO_Routing & ".PPO_Code, a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
'    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
'    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
'    "a.NPI, a.PPO_Plan, a.pricing, a.panel," & flgPPO_Routing & ".Fee_Schedule, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
'    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
'    "From " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers a join " & STRCLIENT_CODE & ".dbo." & flgPPO_Routing & " on a.[85_SSN_TIN] = " & STRCLIENT_CODE & ".dbo." & flgPPO_Routing & ".Tax_ID"
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)

'mainQry = "delete from " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers from " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers join NCAS142.dbo." & flgPPO_Routing & " on Secondary_EDI_Providers.[85_SSN_TIN] = " & STRCLIENT_CODE & ".dbo." & flgPPO_Routing & ".Tax_ID and " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers.PPO_Code = 'NonPar'"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'    End If

'
'Stop
'mainQry = "delete from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers " & _
          "where " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.PPO_Code = 'NonPar' and " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.[bli_key] in ( " & _
          "select bli_key from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers where " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.ppo_code <> 'NonPar' ) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)

End Function


Function Prof_External_ADV142()
'20190124 - we are going off tin and name and tin
'and first init and last name
'and tin and office name

Dim mainQry As String

Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
Dim ADV142_PPO_Code_Values As New ADODB.Recordset

'20131230 - CFC first
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Grandslam_ADV142_Conn

'20190120 - adding a recordset for all PPOs in the ADV142 all_providers database
'ADVPPO
'ADVPPO01
'ADVPPO03
'ADVPPO04
'ADVPPO05
'ADVPPO06
'ADVPPO07
'ADVPPO08
'ADVPPO09
'ADVPPO10
'ADVPPO11
'ADVPPO12
If ADV142_PPO_Code_Values.State = adStateOpen Then ADV142_PPO_Code_Values.Close
mainQry = "SELECT DISTINCT ADV142.dbo.All_Providers.PRV_PPO From ADV142.dbo.All_Providers ORDER BY PRV_PPO "
ADV142_PPO_Code_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic

While Not ADV142_PPO_Code_Values.EOF
'20190120 - end

'20190125 - just tin, first init, last name
'20130815 - Tin, first, last, Addr1
'20190121 - comment out the npConn and the ADV142 line
'If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
'Call Grandslam_ADV142_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "secondary_edi_providers.[82_lAST_ORG], " & _
          "left(secondary_edi_providers.[82_FIRST],1), " & _
          "secondary_edi_providers.[spec_code] " & _
          "  " & _
          "from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers " & _
          "where len(ltrim(rtrim(secondary_edi_providers.[82_FIRST]))) > 0 "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
'20190122 - adding prv_fee_sched - going to sched
mainQry = "select top 1 ADV142.dbo.All_Providers.[prv_spec1], " & _
          "ADV142.dbo.All_Providers.[prv_eff_date], " & _
          "ADV142.dbo.All_Providers.[prv_trm_date], " & _
          "ADV142.dbo.All_Providers.[prv_ppo], " & _
          "ADV142.dbo.All_Providers.[prv_fee_sched] " & _
          "from ADV142.dbo.All_Providers " & _
          "where ADV142.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "ADV142.dbo.All_Providers.[prv_last_name] = '" & GOVTIN(1) & "' and " & _
          "left(ADV142.dbo.All_Providers.[prv_first_name],1) = '" & GOVTIN(2) & "' " & _
          " and " & _
          "ADV142.dbo.All_Providers.[prv_ppo] = '" & ADV142_PPO_Code_Values(0) & "' " & _
          "order by ADV142.dbo.All_Providers.[prv_trm_date], ADV142.dbo.All_Providers.[prv_eff_date]"

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = PHC027.dbo.All_Providers.[prv_spec1] " & _

    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '" & GOV_Values(3) & "', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, '" & GOV_Values(4) & "', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    " from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers a where a.[85_SSN_Tin] = '" & GOVTIN(0) & "' and " & _
    " a.[82_last_org] = '" & GOVTIN(1) & "' and " & _
    " left(a.[82_first],1) = '" & GOVTIN(2) & "' " & _
    "   "
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
"Left(inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
"left(inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
"left(inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(3) & "' AND " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
'          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_id] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend


'20130815 - Tin, last, first, Addr1_FA
'20190121 - comment out the npConn line and the ADV142 line
'If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
'Call Grandslam_ADV142_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "secondary_edi_providers.[85_lAST_ORG] " & _
          "  " & _
          "from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers where " & _
          "len(ltrim(rtrim(secondary_edi_providers.[82_FIRST]))) = 0 "
          GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
'20190122 - adding prv_fee_sched  - will go in sched
mainQry = "select top 1 ADV142.dbo.All_Providers.[prv_spec1], " & _
          "ADV142.dbo.All_Providers.[prv_eff_date], " & _
          "ADV142.dbo.All_Providers.[prv_trm_date], " & _
          "ADV142.dbo.All_Providers.[prv_ppo], " & _
          "ADV142.dbo.All_Providers.[prv_fee_sched] " & _
          "from ADV142.dbo.All_Providers " & _
          "where ADV142.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "ADV142.dbo.All_Providers.[prv_fac/off_name] = '" & GOVTIN(1) & "' " & _
          " " & _
          "and (len(ADV142.dbo.All_Providers.[prv_first_name]) = 0 or ADV142.dbo.All_Providers.[prv_first_name] is null) " & _
          "and ADV142.dbo.All_Providers.[prv_ppo] = '" & ADV142_PPO_Code_Values(0) & "' " & _
          "order by ADV142.dbo.All_Providers.[prv_trm_date], ADV142.dbo.All_Providers.[prv_eff_date]"

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = PHC027.dbo.All_Providers.[prv_spec1] " & _

mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '" & GOV_Values(3) & "', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,'" & GOV_Values(4) & "', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    " from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers a where a.[85_SSN_Tin] = '" & GOVTIN(0) & "' and " & _
    " a.[85_last_org] = '" & GOVTIN(1) & "' " & _
    "   " & _
    "and len(ltrim(rtrim(a.[82_first]))) = 0 "

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
"Left(inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
"left(inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
"left(inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(3) & "' AND " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If

GOVTIN.MoveNext
Wend

ADV142_PPO_Code_Values.MoveNext
Wend



End Function
Function Prof_External_ADV142_Orig()

Dim mainQry As String

Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
Dim ADV142_PPO_Code_Values As New ADODB.Recordset

'20131230 - CFC first
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Grandslam_ADV142_Conn

'20190120 - adding a recordset for all PPOs in the ADV142 all_providers database
'ADVPPO
'ADVPPO01
'ADVPPO03
'ADVPPO04
'ADVPPO05
'ADVPPO06
'ADVPPO07
'ADVPPO08
'ADVPPO09
'ADVPPO10
'ADVPPO11
'ADVPPO12
If ADV142_PPO_Code_Values.State = adStateOpen Then ADV142_PPO_Code_Values.Close
mainQry = "SELECT DISTINCT ADV142.dbo.All_Providers.PRV_PPO From ADV142.dbo.All_Providers ORDER BY PRV_PPO "
ADV142_PPO_Code_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic

While Not ADV142_PPO_Code_Values.EOF
'20190120 - end

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct BLI_ID from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers " & _
"where " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.ppo_code <> '" & ADV142_PPO_Code_Values(0) & "' "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound


While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
'20190121 - adding prv_fee_sched - going to contract
mainQry = "select top 1 ADV142.dbo.All_Providers.[prv_spec1], " & _
          "ADV142.dbo.All_Providers.[prv_eff_date], " & _
          "ADV142.dbo.All_Providers.[prv_trm_date], " & _
          "ADV142.dbo.All_Providers.[prv_ppo], " & _
          "ADV142.dbo.All_Providers.[prv_fee_sched] " & _
          "from ADV142.dbo.All_Providers " & _
          "where ADV142.dbo.All_Providers.prv_prov_id = '" & GOVTIN(0) & "' " & _
          "and ADV142.dbo.All_Providers.[prv_ppo] = '" & ADV142_PPO_Code_Values(0) & "' " & _
          "order by ADV142.dbo.All_Providers.[prv_trm_date], ADV142.dbo.All_Providers.[prv_eff_date]"

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '" & GOV_Values(3) & "', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, '" & GOV_Values(4) & "', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers a where a.[bli_id] = '" & GOVTIN(0) & "' " & _
    "  "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'    "From " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers a join " & STRCLIENT_CODE & ".dbo." & flgPPO_Routing & " on a.[85_SSN_TIN] = " & STRCLIENT_CODE & ".dbo." & flgPPO_Routing & ".Tax_ID"

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & _
          " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & _
          " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
          " where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_id] = '" & GOVTIN(0) & "' " & _
          " and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & _
          " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20130815 - end BLI = bli id


'20130815 - Tin, first, last, Addr1
'20190121 - comment out the npConn and the ADV142 line
'If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
'Call Grandslam_ADV142_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "secondary_edi_providers.[82_lAST_ORG], " & _
          "secondary_edi_providers.[82_FIRST], " & _
          "secondary_edi_providers.[spec_code], " & _
          "secondary_edi_providers.[ZP4_Addr1] " & _
          "from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers " & _
          "where len(ltrim(rtrim(secondary_edi_providers.[82_FIRST]))) > 0 "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
'20190122 - adding prv_fee_sched - going to sched
mainQry = "select top 1 ADV142.dbo.All_Providers.[prv_spec1], " & _
          "ADV142.dbo.All_Providers.[prv_eff_date], " & _
          "ADV142.dbo.All_Providers.[prv_trm_date], " & _
          "ADV142.dbo.All_Providers.[prv_ppo], " & _
          "ADV142.dbo.All_Providers.[prv_fee_sched] " & _
          "from ADV142.dbo.All_Providers " & _
          "where ADV142.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "ADV142.dbo.All_Providers.[prv_last_name] = '" & GOVTIN(1) & "' and " & _
          "ADV142.dbo.All_Providers.[prv_first_name] = '" & GOVTIN(2) & "' and " & _
          "ADV142.dbo.All_Providers.[prv_addr1] = '" & GOVTIN(3) & "' and " & _
          "ADV142.dbo.All_Providers.[prv_ppo] = '" & ADV142_PPO_Code_Values(0) & "' " & _
          "order by ADV142.dbo.All_Providers.[prv_trm_date], ADV142.dbo.All_Providers.[prv_eff_date]"

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = PHC027.dbo.All_Providers.[prv_spec1] " & _

    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '" & GOV_Values(3) & "', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, '" & GOV_Values(4) & "', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    " from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers a where a.[85_SSN_Tin] = '" & GOVTIN(0) & "' and " & _
    " a.[82_last_org] = '" & GOVTIN(1) & "' and " & _
    " a.[82_first] = '" & GOVTIN(2) & "' " & _
    " and a.zp4_addr1 =  '" & GOVTIN(3) & "' "
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
"Left(inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
"left(inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
"left(inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(3) & "' AND " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
'          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_id] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20130815 - Tin, first, last, Addr1




'20130815 - Tin, last, first, Addr1_FA
'20190121 - comment out the npConn line and the ADV142 line
'If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
'Call Grandslam_ADV142_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "secondary_edi_providers.[85_lAST_ORG], " & _
          "secondary_edi_providers.[ZP4_Addr1] " & _
          "from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers where " & _
          "len(ltrim(rtrim(secondary_edi_providers.[82_FIRST]))) = 0 "
          GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
'20190122 - adding prv_fee_sched  - will go in sched
mainQry = "select top 1 ADV142.dbo.All_Providers.[prv_spec1], " & _
          "ADV142.dbo.All_Providers.[prv_eff_date], " & _
          "ADV142.dbo.All_Providers.[prv_trm_date], " & _
          "ADV142.dbo.All_Providers.[prv_ppo], " & _
          "ADV142.dbo.All_Providers.[prv_fee_sched] " & _
          "from ADV142.dbo.All_Providers " & _
          "where ADV142.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "ADV142.dbo.All_Providers.[prv_fac/off_name] = '" & GOVTIN(1) & "' and " & _
          "ADV142.dbo.All_Providers.[prv_addr1] = '" & GOVTIN(2) & "' " & _
          "and (len(ADV142.dbo.All_Providers.[prv_first_name]) = 0 or ADV142.dbo.All_Providers.[prv_first_name] is null) " & _
          "and ADV142.dbo.All_Providers.[prv_ppo] = '" & ADV142_PPO_Code_Values(0) & "' " & _
          "order by ADV142.dbo.All_Providers.[prv_trm_date], ADV142.dbo.All_Providers.[prv_eff_date]"

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = PHC027.dbo.All_Providers.[prv_spec1] " & _

mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '" & GOV_Values(3) & "', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,'" & GOV_Values(4) & "', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    " from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers a where a.[85_SSN_Tin] = '" & GOVTIN(0) & "' and " & _
    " a.[85_last_org] = '" & GOVTIN(1) & "' " & _
    " and a.zp4_addr1= '" & GOVTIN(2) & "' " & _
    "and len(ltrim(rtrim(a.[82_first]))) = 0 "

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
"Left(inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
"left(inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
"left(inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(3) & "' AND " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If

GOVTIN.MoveNext
Wend

ADV142_PPO_Code_Values.MoveNext
Wend



End Function

Function Prof_External()

Dim mainQry As String

Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset


'20131230 - LFB second
If npConn.State = adStateOpen Then npConn.Close
Call Grandslam_LFB_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct BLI_ID from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 LFB.dbo.All_Providers.[prv_spec1], " & _
          "LFB.dbo.All_Providers.[prv_eff_date], " & _
          "LFB.dbo.All_Providers.[prv_trm_date], " & _
          "LFB.dbo.All_Providers.[prv_ppo] " & _
          "from LFB.dbo.All_Providers " & _
          "where LFB.dbo.All_Providers.prv_prov_id = '" & GOVTIN(0) & "' " & _
          "and LFB.dbo.All_Providers.[prv_ppo] in ('LFB') " & _
          "order by LFB.dbo.All_Providers.[prv_trm_date], LFB.dbo.All_Providers.[prv_eff_date]"

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then
'20190123 - setting a.Sched to '', came after a.panel
    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '223', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,'', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers a where a.[bli_id] = '" & GOVTIN(0) & "' " & _
    "  "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'    "From " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers a join " & STRCLIENT_CODE & ".dbo." & flgPPO_Routing & " on a.[85_SSN_TIN] = " & STRCLIENT_CODE & ".dbo." & flgPPO_Routing & ".Tax_ID"

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & _
          " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & _
          " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
          " where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_id] = '" & GOVTIN(0) & "' " & _
          " and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & _
          " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20130815 - end BLI = bli id

'20130815 - Tin, first, last, Addr1
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn

Call Grandslam_LFB_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "secondary_edi_providers.[82_lAST_ORG], " & _
          "secondary_edi_providers.[82_FIRST], " & _
          "secondary_edi_providers.[spec_code], " & _
          "secondary_edi_providers.[ZP4_Addr1] " & _
          "from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers " & _
          "where len(ltrim(rtrim(secondary_edi_providers.[82_FIRST]))) > 0 "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 LFB.dbo.All_Providers.[prv_spec1], " & _
          "LFB.dbo.All_Providers.[prv_eff_date], " & _
          "LFB.dbo.All_Providers.[prv_trm_date], " & _
          "LFB.dbo.All_Providers.[prv_ppo] " & _
          "from LFB.dbo.All_Providers " & _
          "where LFB.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "LFB.dbo.All_Providers.[prv_last_name] = '" & GOVTIN(1) & "' and " & _
          "LFB.dbo.All_Providers.[prv_first_name] = '" & GOVTIN(2) & "' and " & _
          "LFB.dbo.All_Providers.[prv_addr1] = '" & GOVTIN(3) & "' and " & _
          "LFB.dbo.All_Providers.[prv_ppo] in ('LFB') " & _
          "order by LFB.dbo.All_Providers.[prv_trm_date], LFB.dbo.All_Providers.[prv_eff_date]"

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = PHC027.dbo.All_Providers.[prv_spec1] " & _
'20190123 - setting a.Sched to '', came after a.panel
    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '223', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,'', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    " from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers a where a.[85_SSN_Tin] = '" & GOVTIN(0) & "' and " & _
    " a.[82_last_org] = '" & GOVTIN(1) & "' and " & _
    " a.[82_first] = '" & GOVTIN(2) & "' " & _
    " and a.zp4_addr1 =  '" & GOVTIN(3) & "' "
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
"Left(inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
"left(inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
"left(inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(3) & "' AND " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
'          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_id] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20130815 - Tin, first, last, Addr1

'20130815 - Tin, last, first, Addr1_FA
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Grandslam_LFB_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "secondary_edi_providers.[85_lAST_ORG], " & _
          "secondary_edi_providers.[ZP4_Addr1] " & _
          "from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers where " & _
          "len(ltrim(rtrim(secondary_edi_providers.[82_FIRST]))) = 0 "
          GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 LFB.dbo.All_Providers.[prv_spec1], " & _
          "LFB.dbo.All_Providers.[prv_eff_date], " & _
          "LFB.dbo.All_Providers.[prv_trm_date], " & _
          "LFB.dbo.All_Providers.[prv_ppo] " & _
          "from LFB.dbo.All_Providers " & _
          "where LFB.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "LFB.dbo.All_Providers.[prv_fac/off_name] = '" & GOVTIN(1) & "' and " & _
          "LFB.dbo.All_Providers.[prv_addr1] = '" & GOVTIN(2) & "' " & _
          "and (len(LFB.dbo.All_Providers.[prv_first_name]) = 0 or LFB.dbo.All_Providers.[prv_first_name] is null) " & _
          "and LFB.dbo.All_Providers.[prv_ppo] in ('LFB') " & _
          "order by LFB.dbo.All_Providers.[prv_trm_date], LFB.dbo.All_Providers.[prv_eff_date]"

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = PHC027.dbo.All_Providers.[prv_spec1] " & _
'20190123 - setting a.Sched to '', came after a.panel
mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '223', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,'', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    " from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers a where a.[85_SSN_Tin] = '" & GOVTIN(0) & "' and " & _
    " a.[85_last_org] = '" & GOVTIN(1) & "' " & _
    " and a.zp4_addr1= '" & GOVTIN(2) & "' " & _
    "and len(ltrim(rtrim(a.[82_first]))) = 0 "

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
"Left(inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
"left(inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
"left(inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(3) & "' AND " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If

GOVTIN.MoveNext
Wend

End Function
Function Prof_External_before_20190424()

Dim mainQry As String

Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset

'20131230 - CFC first
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Grandslam_CFC_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct BLI_ID from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 CFC.dbo.All_Providers.[prv_spec1], " & _
          "CFC.dbo.All_Providers.[prv_eff_date], " & _
          "CFC.dbo.All_Providers.[prv_trm_date], " & _
          "CFC.dbo.All_Providers.[prv_ppo] " & _
          "from CFC.dbo.All_Providers " & _
          "where CFC.dbo.All_Providers.prv_prov_id = '" & GOVTIN(0) & "' " & _
          "and CFC.dbo.All_Providers.[prv_ppo] in ('143') " & _
          "order by CFC.dbo.All_Providers.[prv_trm_date], CFC.dbo.All_Providers.[prv_eff_date]"

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'20190123 - setting a.sched to '', came after a.panel
    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '" & GOV_Values(3) & "', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,'', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers a where a.[bli_id] = '" & GOVTIN(0) & "' " & _
    "  "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'    "From " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers a join " & STRCLIENT_CODE & ".dbo." & flgPPO_Routing & " on a.[85_SSN_TIN] = " & STRCLIENT_CODE & ".dbo." & flgPPO_Routing & ".Tax_ID"

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & _
          " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & _
          " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
          " where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_id] = '" & GOVTIN(0) & "' " & _
          " and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & _
          " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20130815 - end BLI = bli id

'20140113 - 144 start

If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Grandslam_CFC_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct BLI_ID from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 CFC.dbo.All_Providers.[prv_spec1], " & _
          "CFC.dbo.All_Providers.[prv_eff_date], " & _
          "CFC.dbo.All_Providers.[prv_trm_date], " & _
          "CFC.dbo.All_Providers.[prv_ppo] " & _
          "from CFC.dbo.All_Providers " & _
          "where CFC.dbo.All_Providers.prv_prov_id = '" & GOVTIN(0) & "' " & _
          "and CFC.dbo.All_Providers.[prv_ppo] = '144' " & _
          "order by CFC.dbo.All_Providers.[prv_trm_date], CFC.dbo.All_Providers.[prv_eff_date]"

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'20190123 - setting a.Sched to '', came after a.panel
    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '" & GOV_Values(3) & "', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,'', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers a where a.[bli_id] = '" & GOVTIN(0) & "' " & _
    "  "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'    "From " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers a join " & STRCLIENT_CODE & ".dbo." & flgPPO_Routing & " on a.[85_SSN_TIN] = " & STRCLIENT_CODE & ".dbo." & flgPPO_Routing & ".Tax_ID"

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & _
          " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & _
          " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
          " where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_id] = '" & GOVTIN(0) & "' " & _
          " and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & _
          " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend

'20140113 - 144 end

'20140114 - 027 start
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Grandslam_CFC_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct BLI_ID from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 CFC.dbo.All_Providers.[prv_spec1], " & _
          "CFC.dbo.All_Providers.[prv_eff_date], " & _
          "CFC.dbo.All_Providers.[prv_trm_date], " & _
          "CFC.dbo.All_Providers.[prv_ppo] " & _
          "from CFC.dbo.All_Providers " & _
          "where CFC.dbo.All_Providers.prv_prov_id = '" & GOVTIN(0) & "' " & _
          "and CFC.dbo.All_Providers.[prv_ppo] in ('027') " & _
          "order by CFC.dbo.All_Providers.[prv_trm_date], CFC.dbo.All_Providers.[prv_eff_date]"

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'20190123 - setting a.Sched to '', came after a.panel
    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '" & GOV_Values(3) & "', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,'', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers a where a.[bli_id] = '" & GOVTIN(0) & "' " & _
    "  "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'    "From " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers a join " & STRCLIENT_CODE & ".dbo." & flgPPO_Routing & " on a.[85_SSN_TIN] = " & STRCLIENT_CODE & ".dbo." & flgPPO_Routing & ".Tax_ID"

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & _
          " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & _
          " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
          " where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_id] = '" & GOVTIN(0) & "' " & _
          " and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & _
          " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20140114 - 027 end

'20130815 - Tin, first, last, Addr1
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Grandslam_CFC_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "secondary_edi_providers.[82_lAST_ORG], " & _
          "secondary_edi_providers.[82_FIRST], " & _
          "secondary_edi_providers.[spec_code], " & _
          "secondary_edi_providers.[ZP4_Addr1] " & _
          "from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers " & _
          "where len(ltrim(rtrim(secondary_edi_providers.[82_FIRST]))) > 0 "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 CFC.dbo.All_Providers.[prv_spec1], " & _
          "CFC.dbo.All_Providers.[prv_eff_date], " & _
          "CFC.dbo.All_Providers.[prv_trm_date], " & _
          "CFC.dbo.All_Providers.[prv_ppo] " & _
          "from CFC.dbo.All_Providers " & _
          "where CFC.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "CFC.dbo.All_Providers.[prv_last_name] = '" & GOVTIN(1) & "' and " & _
          "CFC.dbo.All_Providers.[prv_first_name] = '" & GOVTIN(2) & "' and " & _
          "CFC.dbo.All_Providers.[prv_addr1] = '" & GOVTIN(3) & "' and " & _
          "CFC.dbo.All_Providers.[prv_ppo] = '143' " & _
          "order by CFC.dbo.All_Providers.[prv_trm_date], CFC.dbo.All_Providers.[prv_eff_date]"

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = PHC027.dbo.All_Providers.[prv_spec1] " & _

'20190123 - setting a.sched to '', came after a.panel
    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '" & GOV_Values(3) & "', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,'', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    " from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers a where a.[85_SSN_Tin] = '" & GOVTIN(0) & "' and " & _
    " a.[82_last_org] = '" & GOVTIN(1) & "' and " & _
    " a.[82_first] = '" & GOVTIN(2) & "' " & _
    " and a.zp4_addr1 =  '" & GOVTIN(3) & "' "
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
"Left(inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
"left(inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
"left(inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(3) & "' AND " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
'          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_id] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20130815 - Tin, first, last, Addr1

'20140113 - start 144

If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Grandslam_CFC_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "secondary_edi_providers.[82_lAST_ORG], " & _
          "secondary_edi_providers.[82_FIRST], " & _
          "secondary_edi_providers.[spec_code], " & _
          "secondary_edi_providers.[ZP4_Addr1] " & _
          "from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers " & _
          "where len(ltrim(rtrim(secondary_edi_providers.[82_FIRST]))) > 0 "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 CFC.dbo.All_Providers.[prv_spec1], " & _
          "CFC.dbo.All_Providers.[prv_eff_date], " & _
          "CFC.dbo.All_Providers.[prv_trm_date], " & _
          "CFC.dbo.All_Providers.[prv_ppo] " & _
          "from CFC.dbo.All_Providers " & _
          "where CFC.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "CFC.dbo.All_Providers.[prv_last_name] = '" & GOVTIN(1) & "' and " & _
          "CFC.dbo.All_Providers.[prv_first_name] = '" & GOVTIN(2) & "' and " & _
          "CFC.dbo.All_Providers.[prv_addr1] = '" & GOVTIN(3) & "' and " & _
          "CFC.dbo.All_Providers.[prv_ppo] = '144' " & _
          "order by CFC.dbo.All_Providers.[prv_trm_date], CFC.dbo.All_Providers.[prv_eff_date]"

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = PHC027.dbo.All_Providers.[prv_spec1] " & _

'20190123 - setting a.Sched to '', came after a.panel
    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '" & GOV_Values(3) & "', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,'', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    " from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers a where a.[85_SSN_Tin] = '" & GOVTIN(0) & "' and " & _
    " a.[82_last_org] = '" & GOVTIN(1) & "' and " & _
    " a.[82_first] = '" & GOVTIN(2) & "' " & _
    " and a.zp4_addr1 =  '" & GOVTIN(3) & "' "
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
"Left(inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
"left(inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
"left(inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(3) & "' AND " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
'          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_id] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20140113 - end 144

'20140114 - 027 start
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Grandslam_CFC_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "secondary_edi_providers.[82_lAST_ORG], " & _
          "secondary_edi_providers.[82_FIRST], " & _
          "secondary_edi_providers.[spec_code], " & _
          "secondary_edi_providers.[ZP4_Addr1] " & _
          "from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers " & _
          "where len(ltrim(rtrim(secondary_edi_providers.[82_FIRST]))) > 0 "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 CFC.dbo.All_Providers.[prv_spec1], " & _
          "CFC.dbo.All_Providers.[prv_eff_date], " & _
          "CFC.dbo.All_Providers.[prv_trm_date], " & _
          "CFC.dbo.All_Providers.[prv_ppo] " & _
          "from CFC.dbo.All_Providers " & _
          "where CFC.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "CFC.dbo.All_Providers.[prv_last_name] = '" & GOVTIN(1) & "' and " & _
          "CFC.dbo.All_Providers.[prv_first_name] = '" & GOVTIN(2) & "' and " & _
          "CFC.dbo.All_Providers.[prv_addr1] = '" & GOVTIN(3) & "' and " & _
          "CFC.dbo.All_Providers.[prv_ppo] = '027' " & _
          "order by CFC.dbo.All_Providers.[prv_trm_date], CFC.dbo.All_Providers.[prv_eff_date]"

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = PHC027.dbo.All_Providers.[prv_spec1] " & _
'20190123 - setting a.Sched to '', came after a.panel
    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '" & GOV_Values(3) & "', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,'', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    " from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers a where a.[85_SSN_Tin] = '" & GOVTIN(0) & "' and " & _
    " a.[82_last_org] = '" & GOVTIN(1) & "' and " & _
    " a.[82_first] = '" & GOVTIN(2) & "' " & _
    " and a.zp4_addr1 =  '" & GOVTIN(3) & "' "
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
"Left(inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
"left(inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
"left(inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(3) & "' AND " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
'          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_id] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20140114 - 027 end


'20130815 - Tin, last, first, Addr1_FA
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Grandslam_CFC_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "secondary_edi_providers.[85_lAST_ORG], " & _
          "secondary_edi_providers.[ZP4_Addr1] " & _
          "from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers where " & _
          "len(ltrim(rtrim(secondary_edi_providers.[82_FIRST]))) = 0 "
          GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 CFC.dbo.All_Providers.[prv_spec1], " & _
          "CFC.dbo.All_Providers.[prv_eff_date], " & _
          "CFC.dbo.All_Providers.[prv_trm_date], " & _
          "CFC.dbo.All_Providers.[prv_ppo] " & _
          "from CFC.dbo.All_Providers " & _
          "where CFC.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "CFC.dbo.All_Providers.[prv_fac/off_name] = '" & GOVTIN(1) & "' and " & _
          "CFC.dbo.All_Providers.[prv_addr1] = '" & GOVTIN(2) & "' " & _
          "and (len(CFC.dbo.All_Providers.[prv_first_name]) = 0 or CFC.dbo.All_Providers.[prv_first_name] is null) " & _
          "and CFC.dbo.All_Providers.[prv_ppo] = '143' " & _
          "order by CFC.dbo.All_Providers.[prv_trm_date], CFC.dbo.All_Providers.[prv_eff_date]"

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = PHC027.dbo.All_Providers.[prv_spec1] " & _
'20190123 - setting a.Sched to '', came after a.panel
mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '" & GOV_Values(3) & "', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,'', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    " from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers a where a.[85_SSN_Tin] = '" & GOVTIN(0) & "' and " & _
    " a.[85_last_org] = '" & GOVTIN(1) & "' " & _
    " and a.zp4_addr1= '" & GOVTIN(2) & "' " & _
    "and len(ltrim(rtrim(a.[82_first]))) = 0 "

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
"Left(inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
"left(inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
"left(inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(3) & "' AND " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If

GOVTIN.MoveNext
Wend

'20140113 - 144 start

If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Grandslam_CFC_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "secondary_edi_providers.[85_lAST_ORG], " & _
          "secondary_edi_providers.[ZP4_Addr1] " & _
          "from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers where " & _
          "len(ltrim(rtrim(secondary_edi_providers.[82_FIRST]))) = 0 "
          GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 CFC.dbo.All_Providers.[prv_spec1], " & _
          "CFC.dbo.All_Providers.[prv_eff_date], " & _
          "CFC.dbo.All_Providers.[prv_trm_date], " & _
          "CFC.dbo.All_Providers.[prv_ppo] " & _
          "from CFC.dbo.All_Providers " & _
          "where CFC.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "CFC.dbo.All_Providers.[prv_fac/off_name] = '" & GOVTIN(1) & "' and " & _
          "CFC.dbo.All_Providers.[prv_addr1] = '" & GOVTIN(2) & "' " & _
          "and (len(CFC.dbo.All_Providers.[prv_first_name]) = 0 or CFC.dbo.All_Providers.[prv_first_name] is null) " & _
          "and CFC.dbo.All_Providers.[prv_ppo] = '144' " & _
          "order by CFC.dbo.All_Providers.[prv_trm_date], CFC.dbo.All_Providers.[prv_eff_date]"

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = PHC027.dbo.All_Providers.[prv_spec1] " & _
'20190123 - setting a.Sched to '', came after a.panel
mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '" & GOV_Values(3) & "', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,'', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    " from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers a where a.[85_SSN_Tin] = '" & GOVTIN(0) & "' and " & _
    " a.[85_last_org] = '" & GOVTIN(1) & "' " & _
    " and a.zp4_addr1= '" & GOVTIN(2) & "' " & _
    "and len(ltrim(rtrim(a.[82_first]))) = 0 "

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
"Left(inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
"left(inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
"left(inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(3) & "' AND " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If

GOVTIN.MoveNext
Wend

'20140113 - 144 end

'20140114 - 027 - start
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Grandslam_CFC_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "secondary_edi_providers.[85_lAST_ORG], " & _
          "secondary_edi_providers.[ZP4_Addr1] " & _
          "from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers where " & _
          "len(ltrim(rtrim(secondary_edi_providers.[82_FIRST]))) = 0 "
          GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 CFC.dbo.All_Providers.[prv_spec1], " & _
          "CFC.dbo.All_Providers.[prv_eff_date], " & _
          "CFC.dbo.All_Providers.[prv_trm_date], " & _
          "CFC.dbo.All_Providers.[prv_ppo] " & _
          "from CFC.dbo.All_Providers " & _
          "where CFC.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "CFC.dbo.All_Providers.[prv_fac/off_name] = '" & GOVTIN(1) & "' and " & _
          "CFC.dbo.All_Providers.[prv_addr1] = '" & GOVTIN(2) & "' " & _
          "and (len(CFC.dbo.All_Providers.[prv_first_name]) = 0 or CFC.dbo.All_Providers.[prv_first_name] is null) " & _
          "and CFC.dbo.All_Providers.[prv_ppo] = '027' " & _
          "order by CFC.dbo.All_Providers.[prv_trm_date], CFC.dbo.All_Providers.[prv_eff_date]"

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = PHC027.dbo.All_Providers.[prv_spec1] " & _
'20190123 - setting a.Sched to '', came after a.panel
mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '" & GOV_Values(3) & "', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,'', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    " from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers a where a.[85_SSN_Tin] = '" & GOVTIN(0) & "' and " & _
    " a.[85_last_org] = '" & GOVTIN(1) & "' " & _
    " and a.zp4_addr1= '" & GOVTIN(2) & "' " & _
    "and len(ltrim(rtrim(a.[82_first]))) = 0 "

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
"Left(inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
"left(inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
"left(inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(3) & "' AND " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If

GOVTIN.MoveNext
Wend
'20140114 - 027 - end

'20131230 - LFB second
If npConn.State = adStateOpen Then npConn.Close
Call Grandslam_LFB_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct BLI_ID from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 LFB.dbo.All_Providers.[prv_spec1], " & _
          "LFB.dbo.All_Providers.[prv_eff_date], " & _
          "LFB.dbo.All_Providers.[prv_trm_date], " & _
          "LFB.dbo.All_Providers.[prv_ppo] " & _
          "from LFB.dbo.All_Providers " & _
          "where LFB.dbo.All_Providers.prv_prov_id = '" & GOVTIN(0) & "' " & _
          "and LFB.dbo.All_Providers.[prv_ppo] in ('LFB') " & _
          "order by LFB.dbo.All_Providers.[prv_trm_date], LFB.dbo.All_Providers.[prv_eff_date]"

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then
'20190123 - setting a.Sched to '', came after a.panel
    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '223', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,'', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers a where a.[bli_id] = '" & GOVTIN(0) & "' " & _
    "  "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'    "From " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers a join " & STRCLIENT_CODE & ".dbo." & flgPPO_Routing & " on a.[85_SSN_TIN] = " & STRCLIENT_CODE & ".dbo." & flgPPO_Routing & ".Tax_ID"

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & _
          " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & _
          " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
          " where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_id] = '" & GOVTIN(0) & "' " & _
          " and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & _
          " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20130815 - end BLI = bli id

'20130815 - Tin, first, last, Addr1
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn

Call Grandslam_LFB_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "secondary_edi_providers.[82_lAST_ORG], " & _
          "secondary_edi_providers.[82_FIRST], " & _
          "secondary_edi_providers.[spec_code], " & _
          "secondary_edi_providers.[ZP4_Addr1] " & _
          "from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers " & _
          "where len(ltrim(rtrim(secondary_edi_providers.[82_FIRST]))) > 0 "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 LFB.dbo.All_Providers.[prv_spec1], " & _
          "LFB.dbo.All_Providers.[prv_eff_date], " & _
          "LFB.dbo.All_Providers.[prv_trm_date], " & _
          "LFB.dbo.All_Providers.[prv_ppo] " & _
          "from LFB.dbo.All_Providers " & _
          "where LFB.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "LFB.dbo.All_Providers.[prv_last_name] = '" & GOVTIN(1) & "' and " & _
          "LFB.dbo.All_Providers.[prv_first_name] = '" & GOVTIN(2) & "' and " & _
          "LFB.dbo.All_Providers.[prv_addr1] = '" & GOVTIN(3) & "' and " & _
          "LFB.dbo.All_Providers.[prv_ppo] in ('LFB') " & _
          "order by LFB.dbo.All_Providers.[prv_trm_date], LFB.dbo.All_Providers.[prv_eff_date]"

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = PHC027.dbo.All_Providers.[prv_spec1] " & _
'20190123 - setting a.Sched to '', came after a.panel
    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '223', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,'', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    " from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers a where a.[85_SSN_Tin] = '" & GOVTIN(0) & "' and " & _
    " a.[82_last_org] = '" & GOVTIN(1) & "' and " & _
    " a.[82_first] = '" & GOVTIN(2) & "' " & _
    " and a.zp4_addr1 =  '" & GOVTIN(3) & "' "
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
"Left(inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
"left(inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
"left(inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(3) & "' AND " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
'          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_id] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20130815 - Tin, first, last, Addr1

'20130815 - Tin, last, first, Addr1_FA
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Grandslam_LFB_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "secondary_edi_providers.[85_lAST_ORG], " & _
          "secondary_edi_providers.[ZP4_Addr1] " & _
          "from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers where " & _
          "len(ltrim(rtrim(secondary_edi_providers.[82_FIRST]))) = 0 "
          GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 LFB.dbo.All_Providers.[prv_spec1], " & _
          "LFB.dbo.All_Providers.[prv_eff_date], " & _
          "LFB.dbo.All_Providers.[prv_trm_date], " & _
          "LFB.dbo.All_Providers.[prv_ppo] " & _
          "from LFB.dbo.All_Providers " & _
          "where LFB.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "LFB.dbo.All_Providers.[prv_fac/off_name] = '" & GOVTIN(1) & "' and " & _
          "LFB.dbo.All_Providers.[prv_addr1] = '" & GOVTIN(2) & "' " & _
          "and (len(LFB.dbo.All_Providers.[prv_first_name]) = 0 or LFB.dbo.All_Providers.[prv_first_name] is null) " & _
          "and LFB.dbo.All_Providers.[prv_ppo] in ('LFB') " & _
          "order by LFB.dbo.All_Providers.[prv_trm_date], LFB.dbo.All_Providers.[prv_eff_date]"

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = PHC027.dbo.All_Providers.[prv_spec1] " & _
'20190123 - setting a.Sched to '', came after a.panel
mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '223', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,'', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    " from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers a where a.[85_SSN_Tin] = '" & GOVTIN(0) & "' and " & _
    " a.[85_last_org] = '" & GOVTIN(1) & "' " & _
    " and a.zp4_addr1= '" & GOVTIN(2) & "' " & _
    "and len(ltrim(rtrim(a.[82_first]))) = 0 "

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
"Left(inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
"left(inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
"left(inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(3) & "' AND " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If

GOVTIN.MoveNext
Wend

End Function

Function Dental_External()

Dim mainQry As String

Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset

'20131230 - CFD first
'Dim mainQry As String

'Dim GOVTIN As New ADODB.Recordset
'Dim GOV_Values As New ADODB.Recordset

'20131227 - going to do NCAS the right way.
'If UCase(flgPPO_Routing) = "PPO_FEE_SCHED_FAC" Then

'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

'20130815 - BLI = bli id
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Grandslam_CFD_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct BLI_ID from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
'20140722 - get PRV_Fee_Sched values too - '" & GOV_Values(4) & "'
mainQry = "select top 1 CFD.dbo.All_Providers.[prv_spec1], " & _
          "CFD.dbo.All_Providers.[prv_eff_date], " & _
          "CFD.dbo.All_Providers.[prv_trm_date], " & _
          "CFD.dbo.All_Providers.[prv_ppo], " & _
          "CFD.dbo.All_Providers.[prv_fee_sched] " & _
          "from CFD.dbo.All_Providers " & _
          "where CFD.dbo.All_Providers.prv_prov_id = '" & GOVTIN(0) & "' " & _
          "and CFD.dbo.All_Providers.[prv_ppo] = '1263' " & _
          "order by CFD.dbo.All_Providers.[prv_trm_date], CFD.dbo.All_Providers.[prv_eff_date]"

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '" & GOV_Values(3) & "', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,'" & GOV_Values(4) & "', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers a where a.[bli_id] = '" & GOVTIN(0) & "' " & _
    "  "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'    "From " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers a join " & STRCLIENT_CODE & ".dbo." & flgPPO_Routing & " on a.[85_SSN_TIN] = " & STRCLIENT_CODE & ".dbo." & flgPPO_Routing & ".Tax_ID"

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & _
          " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & _
          " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
          " where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_id] = '" & GOVTIN(0) & "' " & _
          " and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & _
          " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20130815 - end BLI = bli id

'20140113 - 1264 start
'20140122 - needed to close
If npConn.State = adStateOpen Then npConn.Close
Call Grandslam_CFD_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct BLI_ID from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 CFD.dbo.All_Providers.[prv_spec1], " & _
          "CFD.dbo.All_Providers.[prv_eff_date], " & _
          "CFD.dbo.All_Providers.[prv_trm_date], " & _
          "CFD.dbo.All_Providers.[prv_ppo], " & _
          "CFD.dbo.All_Providers.[prv_fee_sched] " & _
          "from CFD.dbo.All_Providers " & _
          "where CFD.dbo.All_Providers.prv_prov_id = '" & GOVTIN(0) & "' " & _
          "and CFD.dbo.All_Providers.[prv_ppo] = '1264' " & _
          "order by CFD.dbo.All_Providers.[prv_trm_date], CFD.dbo.All_Providers.[prv_eff_date]"

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '" & GOV_Values(3) & "', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,'" & GOV_Values(4) & "', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers a where a.[bli_id] = '" & GOVTIN(0) & "' " & _
    "  "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'    "From " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers a join " & STRCLIENT_CODE & ".dbo." & flgPPO_Routing & " on a.[85_SSN_TIN] = " & STRCLIENT_CODE & ".dbo." & flgPPO_Routing & ".Tax_ID"

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & _
          " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & _
          " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
          " where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_id] = '" & GOVTIN(0) & "' " & _
          " and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & _
          " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20140113 - 1264 end

'20140113 - 1265 start
'20140122 - needed to close
If npConn.State = adStateOpen Then npConn.Close
Call Grandslam_CFD_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct BLI_ID from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 CFD.dbo.All_Providers.[prv_spec1], " & _
          "CFD.dbo.All_Providers.[prv_eff_date], " & _
          "CFD.dbo.All_Providers.[prv_trm_date], " & _
          "CFD.dbo.All_Providers.[prv_ppo], " & _
          "CFD.dbo.All_Providers.[prv_fee_sched] " & _
          "from CFD.dbo.All_Providers " & _
          "where CFD.dbo.All_Providers.prv_prov_id = '" & GOVTIN(0) & "' " & _
          "and CFD.dbo.All_Providers.[prv_ppo] = '1265' " & _
          "order by CFD.dbo.All_Providers.[prv_trm_date], CFD.dbo.All_Providers.[prv_eff_date]"

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '" & GOV_Values(3) & "', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,'" & GOV_Values(4) & "', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers a where a.[bli_id] = '" & GOVTIN(0) & "' " & _
    "  "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'    "From " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers a join " & STRCLIENT_CODE & ".dbo." & flgPPO_Routing & " on a.[85_SSN_TIN] = " & STRCLIENT_CODE & ".dbo." & flgPPO_Routing & ".Tax_ID"

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & _
          " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & _
          " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
          " where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_id] = '" & GOVTIN(0) & "' " & _
          " and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & _
          " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20140113 - 1265 end

'20140122 - needed to close
If npConn.State = adStateOpen Then npConn.Close
'20140113 - 1266 start
Call Grandslam_CFD_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct BLI_ID from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 CFD.dbo.All_Providers.[prv_spec1], " & _
          "CFD.dbo.All_Providers.[prv_eff_date], " & _
          "CFD.dbo.All_Providers.[prv_trm_date], " & _
          "CFD.dbo.All_Providers.[prv_ppo], " & _
          "CFD.dbo.All_Providers.[prv_fee_sched] " & _
          "from CFD.dbo.All_Providers " & _
          "where CFD.dbo.All_Providers.prv_prov_id = '" & GOVTIN(0) & "' " & _
          "and CFD.dbo.All_Providers.[prv_ppo] = '1266' " & _
          "order by CFD.dbo.All_Providers.[prv_trm_date], CFD.dbo.All_Providers.[prv_eff_date]"

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '" & GOV_Values(3) & "', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,'" & GOV_Values(4) & "', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers a where a.[bli_id] = '" & GOVTIN(0) & "' " & _
    "  "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'    "From " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers a join " & STRCLIENT_CODE & ".dbo." & flgPPO_Routing & " on a.[85_SSN_TIN] = " & STRCLIENT_CODE & ".dbo." & flgPPO_Routing & ".Tax_ID"

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & _
          " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & _
          " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
          " where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_id] = '" & GOVTIN(0) & "' " & _
          " and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & _
          " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20140113 - 1266 end

'20130815 - Tin, first, last, Addr1
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Grandslam_CFD_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "secondary_edi_providers.[82_lAST_ORG], " & _
          "secondary_edi_providers.[82_FIRST], " & _
          "secondary_edi_providers.[spec_code], " & _
          "secondary_edi_providers.[ZP4_Addr1] " & _
          "from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers " & _
          "where len(ltrim(rtrim(secondary_edi_providers.[82_FIRST]))) > 0 "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 CFD.dbo.All_Providers.[prv_spec1], " & _
          "CFD.dbo.All_Providers.[prv_eff_date], " & _
          "CFD.dbo.All_Providers.[prv_trm_date], " & _
          "CFD.dbo.All_Providers.[prv_ppo], " & _
          "CFD.dbo.All_Providers.[prv_fee_sched] " & _
          "from CFD.dbo.All_Providers " & _
          "where CFD.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "CFD.dbo.All_Providers.[prv_last_name] = '" & GOVTIN(1) & "' and " & _
          "CFD.dbo.All_Providers.[prv_first_name] = '" & GOVTIN(2) & "' and " & _
          "CFD.dbo.All_Providers.[prv_addr1] = '" & GOVTIN(3) & "' and " & _
          "CFD.dbo.All_Providers.[prv_ppo] = '1263' " & _
          "order by CFD.dbo.All_Providers.[prv_trm_date], CFD.dbo.All_Providers.[prv_eff_date]"

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = PHC027.dbo.All_Providers.[prv_spec1] " & _

    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '" & GOV_Values(3) & "', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,'" & GOV_Values(4) & "', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    " from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers a where a.[85_SSN_Tin] = '" & GOVTIN(0) & "' and " & _
    " a.[82_last_org] = '" & GOVTIN(1) & "' and " & _
    " a.[82_first] = '" & GOVTIN(2) & "' " & _
    " and a.zp4_addr1 =  '" & GOVTIN(3) & "' "
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
"Left(inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
"left(inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
"left(inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(3) & "' AND " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
'          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_id] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20130815 - Tin, first, last, Addr1

'20140113 - 1264 start
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Grandslam_CFD_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "secondary_edi_providers.[82_lAST_ORG], " & _
          "secondary_edi_providers.[82_FIRST], " & _
          "secondary_edi_providers.[spec_code], " & _
          "secondary_edi_providers.[ZP4_Addr1] " & _
          "from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers " & _
          "where len(ltrim(rtrim(secondary_edi_providers.[82_FIRST]))) > 0 "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 CFD.dbo.All_Providers.[prv_spec1], " & _
          "CFD.dbo.All_Providers.[prv_eff_date], " & _
          "CFD.dbo.All_Providers.[prv_trm_date], " & _
          "CFD.dbo.All_Providers.[prv_ppo], " & _
          "CFD.dbo.All_Providers.[prv_fee_sched] " & _
          "from CFD.dbo.All_Providers " & _
          "where CFD.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "CFD.dbo.All_Providers.[prv_last_name] = '" & GOVTIN(1) & "' and " & _
          "CFD.dbo.All_Providers.[prv_first_name] = '" & GOVTIN(2) & "' and " & _
          "CFD.dbo.All_Providers.[prv_addr1] = '" & GOVTIN(3) & "' and " & _
          "CFD.dbo.All_Providers.[prv_ppo] = '1264' " & _
          "order by CFD.dbo.All_Providers.[prv_trm_date], CFD.dbo.All_Providers.[prv_eff_date]"

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = PHC027.dbo.All_Providers.[prv_spec1] " & _

    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '" & GOV_Values(3) & "', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,'" & GOV_Values(4) & "', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    " from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers a where a.[85_SSN_Tin] = '" & GOVTIN(0) & "' and " & _
    " a.[82_last_org] = '" & GOVTIN(1) & "' and " & _
    " a.[82_first] = '" & GOVTIN(2) & "' " & _
    " and a.zp4_addr1 =  '" & GOVTIN(3) & "' "
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
"Left(inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
"left(inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
"left(inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(3) & "' AND " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
'          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_id] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20140113 - 1264 end

'20140113 - 1265 start
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Grandslam_CFD_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "secondary_edi_providers.[82_lAST_ORG], " & _
          "secondary_edi_providers.[82_FIRST], " & _
          "secondary_edi_providers.[spec_code], " & _
          "secondary_edi_providers.[ZP4_Addr1] " & _
          "from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers " & _
          "where len(ltrim(rtrim(secondary_edi_providers.[82_FIRST]))) > 0 "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 CFD.dbo.All_Providers.[prv_spec1], " & _
          "CFD.dbo.All_Providers.[prv_eff_date], " & _
          "CFD.dbo.All_Providers.[prv_trm_date], " & _
          "CFD.dbo.All_Providers.[prv_ppo], " & _
          "CFD.dbo.All_Providers.[prv_fee_sched] " & _
          "from CFD.dbo.All_Providers " & _
          "where CFD.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "CFD.dbo.All_Providers.[prv_last_name] = '" & GOVTIN(1) & "' and " & _
          "CFD.dbo.All_Providers.[prv_first_name] = '" & GOVTIN(2) & "' and " & _
          "CFD.dbo.All_Providers.[prv_addr1] = '" & GOVTIN(3) & "' and " & _
          "CFD.dbo.All_Providers.[prv_ppo] = '1265' " & _
          "order by CFD.dbo.All_Providers.[prv_trm_date], CFD.dbo.All_Providers.[prv_eff_date]"

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = PHC027.dbo.All_Providers.[prv_spec1] " & _

    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '" & GOV_Values(3) & "', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,'" & GOV_Values(4) & "', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    " from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers a where a.[85_SSN_Tin] = '" & GOVTIN(0) & "' and " & _
    " a.[82_last_org] = '" & GOVTIN(1) & "' and " & _
    " a.[82_first] = '" & GOVTIN(2) & "' " & _
    " and a.zp4_addr1 =  '" & GOVTIN(3) & "' "
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
"Left(inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
"left(inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
"left(inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(3) & "' AND " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
'          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_id] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20140113 - 1265 end

'20140113 - 1266 start
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Grandslam_CFD_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "secondary_edi_providers.[82_lAST_ORG], " & _
          "secondary_edi_providers.[82_FIRST], " & _
          "secondary_edi_providers.[spec_code], " & _
          "secondary_edi_providers.[ZP4_Addr1] " & _
          "from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers " & _
          "where len(ltrim(rtrim(secondary_edi_providers.[82_FIRST]))) > 0 "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 CFD.dbo.All_Providers.[prv_spec1], " & _
          "CFD.dbo.All_Providers.[prv_eff_date], " & _
          "CFD.dbo.All_Providers.[prv_trm_date], " & _
          "CFD.dbo.All_Providers.[prv_ppo], " & _
          "CFD.dbo.All_Providers.[prv_fee_sched] " & _
          "from CFD.dbo.All_Providers " & _
          "where CFD.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "CFD.dbo.All_Providers.[prv_last_name] = '" & GOVTIN(1) & "' and " & _
          "CFD.dbo.All_Providers.[prv_first_name] = '" & GOVTIN(2) & "' and " & _
          "CFD.dbo.All_Providers.[prv_addr1] = '" & GOVTIN(3) & "' and " & _
          "CFD.dbo.All_Providers.[prv_ppo] = '1266' " & _
          "order by CFD.dbo.All_Providers.[prv_trm_date], CFD.dbo.All_Providers.[prv_eff_date]"

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = PHC027.dbo.All_Providers.[prv_spec1] " & _

    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '" & GOV_Values(3) & "', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,'" & GOV_Values(4) & "', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    " from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers a where a.[85_SSN_Tin] = '" & GOVTIN(0) & "' and " & _
    " a.[82_last_org] = '" & GOVTIN(1) & "' and " & _
    " a.[82_first] = '" & GOVTIN(2) & "' " & _
    " and a.zp4_addr1 =  '" & GOVTIN(3) & "' "
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
"Left(inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
"left(inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
"left(inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(3) & "' AND " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
'          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_id] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20140113 - 1266 end

'20130815 - Tin, last, first, Addr1_FA
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Grandslam_CFD_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "secondary_edi_providers.[85_lAST_ORG], " & _
          "secondary_edi_providers.[ZP4_Addr1] " & _
          "from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers where " & _
          "len(ltrim(rtrim(secondary_edi_providers.[82_FIRST]))) = 0 "
          GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 CFD.dbo.All_Providers.[prv_spec1], " & _
          "CFD.dbo.All_Providers.[prv_eff_date], " & _
          "CFD.dbo.All_Providers.[prv_trm_date], " & _
          "CFD.dbo.All_Providers.[prv_ppo], " & _
          "CFD.dbo.All_Providers.[prv_fee_sched] " & _
          "from CFD.dbo.All_Providers " & _
          "where CFD.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "CFD.dbo.All_Providers.[prv_fac/off_name] = '" & GOVTIN(1) & "' and " & _
          "CFD.dbo.All_Providers.[prv_addr1] = '" & GOVTIN(2) & "' " & _
          "and (len(CFD.dbo.All_Providers.[prv_first_name]) = 0 or CFD.dbo.All_Providers.[prv_first_name] is null) " & _
          "and CFD.dbo.All_Providers.[prv_ppo] = '1263' " & _
          "order by CFD.dbo.All_Providers.[prv_trm_date], CFD.dbo.All_Providers.[prv_eff_date]"

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = PHC027.dbo.All_Providers.[prv_spec1] " & _

mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '" & GOV_Values(3) & "', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,'" & GOV_Values(4) & "', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    " from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers a where a.[85_SSN_Tin] = '" & GOVTIN(0) & "' and " & _
    " a.[85_last_org] = '" & GOVTIN(1) & "' " & _
    " and a.zp4_addr1= '" & GOVTIN(2) & "' " & _
    "and len(ltrim(rtrim(a.[82_first]))) = 0 "

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
"Left(inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
"left(inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
"left(inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(3) & "' AND " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If

GOVTIN.MoveNext
Wend
'20130815 - end Tin, last, first, Addr1_FA

'20140113 - 1264 start
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Grandslam_CFD_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "secondary_edi_providers.[85_lAST_ORG], " & _
          "secondary_edi_providers.[ZP4_Addr1] " & _
          "from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers where " & _
          "len(ltrim(rtrim(secondary_edi_providers.[82_FIRST]))) = 0 "
          GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 CFD.dbo.All_Providers.[prv_spec1], " & _
          "CFD.dbo.All_Providers.[prv_eff_date], " & _
          "CFD.dbo.All_Providers.[prv_trm_date], " & _
          "CFD.dbo.All_Providers.[prv_ppo], " & _
          "CFD.dbo.All_Providers.[prv_fee_sched] " & _
          "from CFD.dbo.All_Providers " & _
          "where CFD.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "CFD.dbo.All_Providers.[prv_fac/off_name] = '" & GOVTIN(1) & "' and " & _
          "CFD.dbo.All_Providers.[prv_addr1] = '" & GOVTIN(2) & "' " & _
          "and (len(CFD.dbo.All_Providers.[prv_first_name]) = 0 or CFD.dbo.All_Providers.[prv_first_name] is null) " & _
          "and CFD.dbo.All_Providers.[prv_ppo] = '1264' " & _
          "order by CFD.dbo.All_Providers.[prv_trm_date], CFD.dbo.All_Providers.[prv_eff_date]"

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = PHC027.dbo.All_Providers.[prv_spec1] " & _

mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '" & GOV_Values(3) & "', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,'" & GOV_Values(4) & "', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    " from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers a where a.[85_SSN_Tin] = '" & GOVTIN(0) & "' and " & _
    " a.[85_last_org] = '" & GOVTIN(1) & "' " & _
    " and a.zp4_addr1= '" & GOVTIN(2) & "' " & _
    "and len(ltrim(rtrim(a.[82_first]))) = 0 "

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
"Left(inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
"left(inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
"left(inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(3) & "' AND " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If

GOVTIN.MoveNext
Wend
'20140113 - 1264 end

'20140113 - 1265 start
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Grandslam_CFD_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "secondary_edi_providers.[85_lAST_ORG], " & _
          "secondary_edi_providers.[ZP4_Addr1] " & _
          "from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers where " & _
          "len(ltrim(rtrim(secondary_edi_providers.[82_FIRST]))) = 0 "
          GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 CFD.dbo.All_Providers.[prv_spec1], " & _
          "CFD.dbo.All_Providers.[prv_eff_date], " & _
          "CFD.dbo.All_Providers.[prv_trm_date], " & _
          "CFD.dbo.All_Providers.[prv_ppo], " & _
          "CFD.dbo.All_Providers.[prv_fee_sched] " & _
          "from CFD.dbo.All_Providers " & _
          "where CFD.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "CFD.dbo.All_Providers.[prv_fac/off_name] = '" & GOVTIN(1) & "' and " & _
          "CFD.dbo.All_Providers.[prv_addr1] = '" & GOVTIN(2) & "' " & _
          "and (len(CFD.dbo.All_Providers.[prv_first_name]) = 0 or CFD.dbo.All_Providers.[prv_first_name] is null) " & _
          "and CFD.dbo.All_Providers.[prv_ppo] = '1265' " & _
          "order by CFD.dbo.All_Providers.[prv_trm_date], CFD.dbo.All_Providers.[prv_eff_date]"

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = PHC027.dbo.All_Providers.[prv_spec1] " & _

mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '" & GOV_Values(3) & "', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,'" & GOV_Values(4) & "', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    " from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers a where a.[85_SSN_Tin] = '" & GOVTIN(0) & "' and " & _
    " a.[85_last_org] = '" & GOVTIN(1) & "' " & _
    " and a.zp4_addr1= '" & GOVTIN(2) & "' " & _
    "and len(ltrim(rtrim(a.[82_first]))) = 0 "

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
"Left(inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
"left(inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
"left(inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(3) & "' AND " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If

GOVTIN.MoveNext
Wend
'20140113 - 1265 end

'20140113 - 1266 start
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Grandslam_CFD_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "secondary_edi_providers.[85_lAST_ORG], " & _
          "secondary_edi_providers.[ZP4_Addr1] " & _
          "from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers where " & _
          "len(ltrim(rtrim(secondary_edi_providers.[82_FIRST]))) = 0 "
          GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 CFD.dbo.All_Providers.[prv_spec1], " & _
          "CFD.dbo.All_Providers.[prv_eff_date], " & _
          "CFD.dbo.All_Providers.[prv_trm_date], " & _
          "CFD.dbo.All_Providers.[prv_ppo], " & _
          "CFD.dbo.All_Providers.[prv_fee_sched] " & _
          "from CFD.dbo.All_Providers " & _
          "where CFD.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "CFD.dbo.All_Providers.[prv_fac/off_name] = '" & GOVTIN(1) & "' and " & _
          "CFD.dbo.All_Providers.[prv_addr1] = '" & GOVTIN(2) & "' " & _
          "and (len(CFD.dbo.All_Providers.[prv_first_name]) = 0 or CFD.dbo.All_Providers.[prv_first_name] is null) " & _
          "and CFD.dbo.All_Providers.[prv_ppo] = '1266' " & _
          "order by CFD.dbo.All_Providers.[prv_trm_date], CFD.dbo.All_Providers.[prv_eff_date]"

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = PHC027.dbo.All_Providers.[prv_spec1] " & _

mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '" & GOV_Values(3) & "', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,'" & GOV_Values(4) & "', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    " from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers a where a.[85_SSN_Tin] = '" & GOVTIN(0) & "' and " & _
    " a.[85_last_org] = '" & GOVTIN(1) & "' " & _
    " and a.zp4_addr1= '" & GOVTIN(2) & "' " & _
    "and len(ltrim(rtrim(a.[82_first]))) = 0 "

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
"Left(inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
"left(inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
"left(inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(3) & "' AND " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If

GOVTIN.MoveNext
Wend
'20140113 - 1266 end

'20131230 - DMX second
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Grandslam_DMX_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct BLI_ID from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
'20140721 - get PRV_Fee_Sched values too - '" & GOV_Values(4) & "'
mainQry = "select top 1 DMX.dbo.All_Providers.[prv_spec1], " & _
          "DMX.dbo.All_Providers.[prv_eff_date], " & _
          "DMX.dbo.All_Providers.[prv_trm_date], " & _
          "DMX.dbo.All_Providers.[prv_ppo], " & _
          "DMX.dbo.All_Providers.[prv_fee_sched] " & _
          "from DMX.dbo.All_Providers " & _
          "where DMX.dbo.All_Providers.prv_prov_id = '" & GOVTIN(0) & "' " & _
          "and DMX.dbo.All_Providers.[prv_ppo] in ('DMX') " & _
          "order by DMX.dbo.All_Providers.[prv_trm_date], DMX.dbo.All_Providers.[prv_eff_date]"

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '122', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,'" & GOV_Values(4) & "', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers a where a.[bli_id] = '" & GOVTIN(0) & "' " & _
    "  "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'    "From " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers a join " & STRCLIENT_CODE & ".dbo." & flgPPO_Routing & " on a.[85_SSN_TIN] = " & STRCLIENT_CODE & ".dbo." & flgPPO_Routing & ".Tax_ID"

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & _
          " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & _
          " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
          " where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_id] = '" & GOVTIN(0) & "' " & _
          " and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & _
          " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20130815 - end BLI = bli id

'20130815 - Tin, first, last, Addr1
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Grandslam_DMX_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "secondary_edi_providers.[82_lAST_ORG], " & _
          "secondary_edi_providers.[82_FIRST], " & _
          "secondary_edi_providers.[spec_code], " & _
          "secondary_edi_providers.[ZP4_Addr1] " & _
          "from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers " & _
          "where len(ltrim(rtrim(secondary_edi_providers.[82_FIRST]))) > 0 "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 DMX.dbo.All_Providers.[prv_spec1], " & _
          "DMX.dbo.All_Providers.[prv_eff_date], " & _
          "DMX.dbo.All_Providers.[prv_trm_date], " & _
          "DMX.dbo.All_Providers.[prv_ppo], " & _
          "DMX.dbo.All_Providers.[prv_fee_sched] " & _
          "from DMX.dbo.All_Providers " & _
          "where DMX.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "DMX.dbo.All_Providers.[prv_last_name] = '" & GOVTIN(1) & "' and " & _
          "DMX.dbo.All_Providers.[prv_first_name] = '" & GOVTIN(2) & "' and " & _
          "DMX.dbo.All_Providers.[prv_addr1] = '" & GOVTIN(3) & "' and " & _
          "DMX.dbo.All_Providers.[prv_ppo] in ('DMX') " & _
          "order by DMX.dbo.All_Providers.[prv_trm_date], DMX.dbo.All_Providers.[prv_eff_date]"

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = PHC027.dbo.All_Providers.[prv_spec1] " & _

    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '122', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,'" & GOV_Values(4) & "', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    " from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers a where a.[85_SSN_Tin] = '" & GOVTIN(0) & "' and " & _
    " a.[82_last_org] = '" & GOVTIN(1) & "' and " & _
    " a.[82_first] = '" & GOVTIN(2) & "' " & _
    " and a.zp4_addr1 =  '" & GOVTIN(3) & "' "
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
"Left(inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
"left(inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
"left(inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(3) & "' AND " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
'          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_id] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20130815 - Tin, first, last, Addr1

'20130815 - Tin, last, first, Addr1_FA
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Grandslam_DMX_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "secondary_edi_providers.[85_lAST_ORG], " & _
          "secondary_edi_providers.[ZP4_Addr1] " & _
          "from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers where " & _
          "len(ltrim(rtrim(secondary_edi_providers.[82_FIRST]))) = 0 "
          GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 DMX.dbo.All_Providers.[prv_spec1], " & _
          "DMX.dbo.All_Providers.[prv_eff_date], " & _
          "DMX.dbo.All_Providers.[prv_trm_date], " & _
          "DMX.dbo.All_Providers.[prv_ppo], " & _
          "DMX.dbo.All_Providers.[prv_fee_sched] " & _
          "from DMX.dbo.All_Providers " & _
          "where DMX.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "DMX.dbo.All_Providers.[prv_fac/off_name] = '" & GOVTIN(1) & "' and " & _
          "DMX.dbo.All_Providers.[prv_addr1] = '" & GOVTIN(2) & "' " & _
          "and (len(DMX.dbo.All_Providers.[prv_first_name]) = 0 or DMX.dbo.All_Providers.[prv_first_name] is null) " & _
          "and DMX.dbo.All_Providers.[prv_ppo] in ('DMX') " & _
          "order by DMX.dbo.All_Providers.[prv_trm_date], DMX.dbo.All_Providers.[prv_eff_date]"

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = PHC027.dbo.All_Providers.[prv_spec1] " & _

mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', " & _
    "'" & GOV_Values(2) & "', '122', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel,'" & GOV_Values(4) & "', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    " from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers a where a.[85_SSN_Tin] = '" & GOVTIN(0) & "' and " & _
    " a.[85_last_org] = '" & GOVTIN(1) & "' " & _
    " and a.zp4_addr1= '" & GOVTIN(2) & "' " & _
    "and len(ltrim(rtrim(a.[82_first]))) = 0 "

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
"Left(inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
"left(inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
"left(inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(3) & "' AND " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If

GOVTIN.MoveNext
Wend

End Function
Function Dental_External_Fee_Sched_Xref_CFD()
'20140721 - this will:
    'After we do our matching, we will make a call to PPOPRG.dbo.Table_Fee and match on:
    'a.  Fee_Client_ID = 142
    'b.  Fee_PPO_Code = DMX
    'c.  Fee_PPO_Sched = the value that we pulled in from DMX database (codes like 8GP, 1SP, 2GP)
    'Update the value from Fee_Convert_Sched to our current records in Surehit_Clean.
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

If UCase(STRCLIENT_CODE) = "NCAS142" Then
If npConn.State = adStateOpen Then npConn.Close
Call Grandslam_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select sched from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers where PPO_Code in ('1263') "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic


While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close

mainQry = "select PPOPRG.dbo.Table_Fee.[fee_convert_sched]" & _
          "from PPOPRG.dbo.Table_Fee " & _
          "where PPOPRG.dbo.Table_Fee.[fee_ppo_sched] = '" & GOVTIN(0) & "' " & _
          "and (PPOPRG.dbo.Table_Fee.fee_client_id = '142' and fee_ppo_code = 'CFD') "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic

If Not GOV_Values.EOF Then


mainQry = "update " & STRCLIENT_CODE & ".dbo.secondary_edi_providers set " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.[sched] = '" & GOV_Values(0) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.PPO_Code in ('1263') and " & _
          " " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.[sched] = '" & GOVTIN(0) & "' "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If

GOVTIN.MoveNext
Wend

If npConn.State = adStateOpen Then npConn.Close
Call Grandslam_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select sched from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers where PPO_Code in ('1264') "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic


While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close

mainQry = "select PPOPRG.dbo.Table_Fee.[fee_convert_sched]" & _
          "from PPOPRG.dbo.Table_Fee " & _
          "where PPOPRG.dbo.Table_Fee.[fee_ppo_sched] = '" & GOVTIN(0) & "' " & _
          "and (PPOPRG.dbo.Table_Fee.fee_client_id = '142' and fee_ppo_code = 'CFD') "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic

If Not GOV_Values.EOF Then


mainQry = "update " & STRCLIENT_CODE & ".dbo.secondary_edi_providers set " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.[sched] = '" & GOV_Values(0) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.PPO_Code in ('1264') and " & _
          " " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.[sched] = '" & GOVTIN(0) & "' "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If

GOVTIN.MoveNext
Wend

If npConn.State = adStateOpen Then npConn.Close
Call Grandslam_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select sched from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers where PPO_Code in ('1265') "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic


While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close

mainQry = "select PPOPRG.dbo.Table_Fee.[fee_convert_sched]" & _
          "from PPOPRG.dbo.Table_Fee " & _
          "where PPOPRG.dbo.Table_Fee.[fee_ppo_sched] = '" & GOVTIN(0) & "' " & _
          "and (PPOPRG.dbo.Table_Fee.fee_client_id = '142' and fee_ppo_code = 'CFD') "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic

If Not GOV_Values.EOF Then


mainQry = "update " & STRCLIENT_CODE & ".dbo.secondary_edi_providers set " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.[sched] = '" & GOV_Values(0) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.PPO_Code in ('1265') and " & _
          " " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.[sched] = '" & GOVTIN(0) & "' "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If

GOVTIN.MoveNext
Wend


If npConn.State = adStateOpen Then npConn.Close
Call Grandslam_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select sched from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers where PPO_Code in ('1266') "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic


While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close

mainQry = "select PPOPRG.dbo.Table_Fee.[fee_convert_sched]" & _
          "from PPOPRG.dbo.Table_Fee " & _
          "where PPOPRG.dbo.Table_Fee.[fee_ppo_sched] = '" & GOVTIN(0) & "' " & _
          "and (PPOPRG.dbo.Table_Fee.fee_client_id = '142' and fee_ppo_code = 'CFD') "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic

If Not GOV_Values.EOF Then


mainQry = "update " & STRCLIENT_CODE & ".dbo.secondary_edi_providers set " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.[sched] = '" & GOV_Values(0) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.PPO_Code in ('1266') and " & _
          " " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.[sched] = '" & GOVTIN(0) & "' "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If

GOVTIN.MoveNext
Wend

End If
'End If

End Function
Function Dental_External_Fee_Sched_Xref()
'20140721 - this will:
    'After we do our matching, we will make a call to PPOPRG.dbo.Table_Fee and match on:
    'a.  Fee_Client_ID = 142
    'b.  Fee_PPO_Code = DMX
    'c.  Fee_PPO_Sched = the value that we pulled in from DMX database (codes like 8GP, 1SP, 2GP)
    'Update the value from Fee_Convert_Sched to our current records in Surehit_Clean.
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

If UCase(STRCLIENT_CODE) = "NCAS142" Then
If npConn.State = adStateOpen Then npConn.Close
Call Grandslam_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select sched from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers where PPO_Code in ('122') "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic


While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close

mainQry = "select PPOPRG.dbo.Table_Fee.[fee_convert_sched]" & _
          "from PPOPRG.dbo.Table_Fee " & _
          "where PPOPRG.dbo.Table_Fee.[fee_ppo_sched] = '" & GOVTIN(0) & "' " & _
          "and (PPOPRG.dbo.Table_Fee.fee_client_id = '142' and fee_ppo_code = 'DMX') "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic

If Not GOV_Values.EOF Then


mainQry = "update " & STRCLIENT_CODE & ".dbo.secondary_edi_providers set " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.[sched] = '" & GOV_Values(0) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.PPO_Code in ('122') and " & _
          " " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.[sched] = '" & GOVTIN(0) & "' "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If

GOVTIN.MoveNext
Wend

End If
'End If

End Function

Function PPO_By_Tin_Updating()
If flgPPObyTinClient = "Y" Or flgPPObyTinClient = "y" Then

'djs added the set identity as the first line.
'mainQry = "SET IDENTITY_INSERT Secondary_EDI_Providers ON
'20120315 - djs need to map the outbound ppo code here, to ensure delete of nonPar recs.
'20120316 - going to update PPO = it's outbound value to only have the nonpars run thru the cross ref.
mainQry = "UPDATE a SET a.PPO_Code =  b.Outbound_PPO_Code from " & STRCLIENT_CODE & ".dbo.secondary_EDI_providers a, Surehit.dbo.PPO_Xref  b Where a.PPO_Code = b.Inbound_PPo_code And a.Client_Code = b.Client_Code"
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20120404 - orig:
'mainQry = "INSERT INTO Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
"[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
"ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
"contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
"select Secondary_EDI_Providers.Sub_Entity_Code, Secondary_EDI_Providers.Sub_Type, Secondary_EDI_Providers.Sub_Name, Secondary_EDI_Providers.Sub_ID_Code_Qual, Secondary_EDI_Providers.Sub_ID_Code, Secondary_EDI_Providers.Sub_Entity_Code40, Secondary_EDI_Providers.Sub_Type40, Secondary_EDI_Providers.Sub_Name40, Secondary_EDI_Providers.Sub_ID_Code_Qual40, Secondary_EDI_Providers.Sub_ID_Code40, Secondary_EDI_Providers.Tel_Number, Secondary_EDI_Providers.Fax_Number,  " & _
"Secondary_EDI_Providers.[85_Entity_ID_Code], Secondary_EDI_Providers.[85_Type], Secondary_EDI_Providers.[85_Last_org], Secondary_EDI_Providers.[85_First], Secondary_EDI_Providers.[85_Middle], Secondary_EDI_Providers.[85_Prefix], Secondary_EDI_Providers.[85_Suffix], Secondary_EDI_Providers.[85_ID_Code_Qual], Secondary_EDI_Providers.[85_SSN_TIN], Secondary_EDI_Providers.[85_Addr1], Secondary_EDI_Providers.[85_Addr2], Secondary_EDI_Providers.[85_City], Secondary_EDI_Providers.[85_State], Secondary_EDI_Providers.[85_Zip], Secondary_EDI_Providers.[85_Country], " & _
"Secondary_EDI_Providers.BLI_ID, Secondary_EDI_Providers.Claim_Num, Secondary_EDI_Providers.[82_Entity_ID_Code], Secondary_EDI_Providers.[82_Type], Secondary_EDI_Providers.[82_Last_org], Secondary_EDI_Providers.[82_First], Secondary_EDI_Providers.[82_Middle], Secondary_EDI_Providers.[82_Prefix], Secondary_EDI_Providers.[82_Suffix], Secondary_EDI_Providers.PRV_Degree, Secondary_EDI_Providers.Spec_Code, Secondary_EDI_Providers.Medicare_Number, Secondary_EDI_Providers.Medicaid_Number, Secondary_EDI_Providers.UPIN_Number, " & STRCLIENT_CODE & ".dbo.PPO_by_Tin.Eff_Date, " & _
"Secondary_EDI_Providers.Termination_Date, " & STRCLIENT_CODE & ".dbo.PPO_by_Tin.PPO, Secondary_EDI_Providers.FA_Entity_ID_Code, Secondary_EDI_Providers.FA_Type, Secondary_EDI_Providers.FA_Last_Org, Secondary_EDI_Providers.FA_Addr1, Secondary_EDI_Providers.FA_Addr2, Secondary_EDI_Providers.FA_City, Secondary_EDI_Providers.FA_State, Secondary_EDI_Providers.FA_Zip, Secondary_EDI_Providers.FA_Country, Secondary_EDI_Providers.Pos, Secondary_EDI_Providers.ZP4_Addr1, Secondary_EDI_Providers.ZP4_City, Secondary_EDI_Providers.ZP4_State, Secondary_EDI_Providers.ZP4_Zip, Secondary_EDI_Providers.ZP4_Zip4, Secondary_EDI_Providers.ZP4_County,  " & _
"Secondary_EDI_Providers.ZP4_leftovers, Secondary_EDI_Providers.ZP4_DPVConfirm, Secondary_EDI_Providers.ZP4_Addr2, Secondary_EDI_Providers.ZP4_Errors, Secondary_EDI_Providers.BLI_Key, Secondary_EDI_Providers.ZP4_Addr1_FA, Secondary_EDI_Providers.ZP4_City_FA, Secondary_EDI_Providers.ZP4_State_FA, Secondary_EDI_Providers.ZP4_Zip_FA, Secondary_EDI_Providers.ZP4_Zip4_FA, Secondary_EDI_Providers.ZP4_County_FA, Secondary_EDI_Providers.ZP4_leftovers_FA, Secondary_EDI_Providers.ZP4_DPVConfirm_FA, Secondary_EDI_Providers.ZP4_Errors_FA,  " & _
"Secondary_EDI_Providers.Client_code, Secondary_EDI_Providers.In_file, Secondary_EDI_Providers.NetPay, Secondary_edi_providers.discount, Secondary_EDI_Providers.HCP13Segment, Secondary_EDI_Providers.CheckExternal, Secondary_EDI_Providers.Err_type, Secondary_EDI_Providers.Err_resolution, Secondary_EDI_Providers.BLI_last_org, Secondary_EDI_Providers.HCP01, Secondary_EDI_Providers.Service_From, Secondary_EDI_Providers.Service_To, Secondary_EDI_Providers.Original_PPO, Secondary_EDI_Providers.RefF8, Secondary_EDI_Providers.RefEI, Secondary_EDI_Providers.RefSY,  " & _
"Secondary_EDI_Providers.NPI, Secondary_EDI_Providers.PPO_Plan, Secondary_EDI_Providers.pricing, Secondary_EDI_Providers.panel, Secondary_EDI_Providers.sched, Secondary_EDI_Providers.dtype, Secondary_EDI_Providers.drate, Secondary_EDI_Providers.contract, Secondary_EDI_Providers.contract2, Secondary_EDI_Providers.contract_style, Secondary_EDI_Providers.Release_Flag, Secondary_EDI_Providers.Lookup_Result, Secondary_EDI_Providers.PPO_Sent, Secondary_EDI_Providers.Match_Date, Secondary_EDI_Providers.Match_File, Secondary_EDI_Providers.Match_Net, Secondary_EDI_Providers.Match_PRV,  " & _
"Secondary_EDI_Providers.NetChoice, Secondary_EDI_Providers.Srule, Secondary_EDI_Providers.COB, Secondary_EDI_Providers.No_Loc , Secondary_EDI_Providers.Ref_Count, Secondary_EDI_Providers.NM187, Secondary_EDI_Providers.HCP04, Secondary_EDI_Providers.Pay_To, Secondary_EDI_Providers.NM185_Pos, Secondary_EDI_Providers.[82_NPI], Secondary_EDI_Providers.REF_D9 " & _
"From Secondary_EDI_Providers join " & STRCLIENT_CODE & ".dbo.PPO_by_Tin on Secondary_EDI_Providers.[85_SSN_TIN] = rtrim(" & STRCLIENT_CODE & ".dbo.PPO_by_Tin.Tax_Id) where secondary_EDI_Providers.PPO_Code = '' "

'20120404 - djs - need to not do it where T1 in the HCP13 segment
mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
"[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
"ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
"contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
"select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
"a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
"a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.Spec_Code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, " & STRCLIENT_CODE & ".dbo.PPO_by_Tin.Eff_Date, " & _
"a.Termination_Date, " & STRCLIENT_CODE & ".dbo.PPO_by_Tin.PPO, a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
"a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
"a.Client_code, a.In_file, a.NetPay, a.discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
"a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
"a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.REF_D9 " & _
"From " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers a join " & STRCLIENT_CODE & ".dbo.PPO_by_Tin on a.[85_SSN_TIN] = rtrim(" & STRCLIENT_CODE & ".dbo.PPO_by_Tin.Tax_Id) where " & _
"a.PPO_Code = '' and HCP13Segment <> 'T1' and HCP13Segment <> 'T3' and HCP13Segment <> 'T3' and HCP13Segment <> 'T4' and HCP13Segment <> 'T5' and HCP13Segment <> 'T6' "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20131008 - DJS
'changed the above to account for T1 - T6
'orig:
'"From " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers a join " & STRCLIENT_CODE & ".dbo.PPO_by_Tin on a.[85_SSN_TIN] = rtrim(" & STRCLIENT_CODE & ".dbo.PPO_by_Tin.Tax_Id) where a.PPO_Code = '' and HCP13Segment <> 'T1' "


'20120316 - need to do above where TIN xref = "" --- DONE!
'where secondary_EDI_Providers.PPO_Code = ""

'SQLppo = "DELETE from  " & STRCLIENT_CODE & ".dbo.Claims_Count where File_Name = " & "'" & inputFile & "'"
'    checkret = ExecuteSQL2(SQLppo, spErr, sqlRow)

'djs turned identity insert off again.
'mainQry = "SET IDENTITY_INSERT Secondary_EDI_Providers OFF"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)

mainQry = "update " & STRCLIENT_CODE & ".dbo.secondary_edi_providers set termination_date=space(0) where termination_date='99999999'"
x = ExecuteSQL2(mainQry, spErr, sqlRow)

If flgNPIexport = "N" Then
mainQry = "update " & STRCLIENT_CODE & ".dbo.secondary_edi_providers set NPI=space(0)"
x = ExecuteSQL2(mainQry, spErr, sqlRow)
End If



'20120315 - djs need to map the outbound ppo code here, to ensure delete of nonPar recs.
'mainQry = "UPDATE a SET a.PPO_Code =  b.Outbound_PPO_Code from secondary_EDI_providers a, Surehit.dbo.PPO_Xref  b Where a.PPO_Code = b.Inbound_PPo_code And a.Client_Code = b.Client_Code"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20120404 - ORIG:
'mainQry = "delete from Secondary_EDI_Providers from Secondary_EDI_Providers join " & STRCLIENT_CODE & ".dbo.PPO_by_Tin on Secondary_EDI_Providers.[85_SSN_TIN] = rtrim(" & STRCLIENT_CODE & ".dbo.PPO_by_Tin.Tax_Id) and (Secondary_EDI_Providers.PPO_Code = 'NonPar' or Secondary_EDI_Providers.PPO_Code = '')"

'20130515 - djs - Gerard says we dont need the PPO_by_Tin table anymore, claims look normal for PKN061
'20120404 - DJS  - but not where we have T1 as the HCP13 value
'mainQry = "delete from " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers from " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers join " & STRCLIENT_CODE & ".dbo.PPO_by_Tin on " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.[85_SSN_TIN] = rtrim(" & STRCLIENT_CODE & ".dbo.PPO_by_Tin.Tax_Id) and (" & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.PPO_Code = 'NonPar' or " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.PPO_Code = '') and HCP13Segment <> 'T1' "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
End If
End Function
Function Secondary_prv_match()

'20150309 - checking edi_networks_BLUE and edi_providers_BLUE if it's a BLUE file.
If UCase(STRCLIENT_CODE) = "ACS158" And flgPrePend_PRV = "BLUE_" Then
shConn.Execute "UPDATE a set match_prv='1' From " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers a Where a.BLI_Key = (Select max(BLI_Key) from " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers  b where a.BLI_ID = b.BLI_ID group by BLI_ID) and not exists (Select * from  " & STRCLIENT_CODE & ".dbo.EDI_Providers_BLue c where a.BLI_ID = c.BLI_ID ) AND BLI_ID NOT LIKE '* BLIerror *' "
Else
'shConn.Execute "UPDATE a set match_prv='1' From " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers a Where a.BLI_Key = (Select max(BLI_Key) from " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers  b where a.BLI_ID = b.BLI_ID group by BLI_ID) and not exists (Select * from  " & STRCLIENT_CODE & ".dbo.EDI_Providers c where a.BLI_ID = c.BLI_ID ) AND BLI_ID NOT LIKE '* BLIerror *' "
'20200924
'20201006
'20201012 - we will set the flag for this being an enhanced client since we are building the criteria out, which may or may not be enabled in the Client table
If flgEnhancedClient = "Y" Then
mainQry = "update a set match_prv = '1' from " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers a " & _
          "Where a.BLI_Key = (Select max(BLI_Key) from " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers  b where a.BLI_ID = b.BLI_ID "
          
If flgNewRecsWithDifferentTinGetIdentityKey = "Y" Then
    mainQry = mainQry + " and a.[85_SSN_TIN] = b.[85_SSN_TIN] "
End If

If flgNewRecsWithDifferentNPIGetIdentityKey = "Y" Then
    '20220330 - need to account for the double NPI:
    If UCase(flgExportBothNPIs) = "Y" Then
        mainQry = mainQry + " and a.[85_NPI] = b.[85_NPI] and a.[82_NPI] = b.[82_NPI] "
    Else
        mainQry = mainQry + " and a.[NPI] = b.[NPI] "
    End If
End If

If flgNewRecsWithDifferentOfficeGetIdentityKey = "Y" Then
    mainQry = mainQry + " and a.[BLI_Office_Key] = b.[BLI_Office_Key] "
End If

mainQry = mainQry + " group by bli_id "

If flgNewRecsWithDifferentTinGetIdentityKey = "Y" Then
    mainQry = mainQry + " , [85_SSN_TIN] "
End If

If flgNewRecsWithDifferentNPIGetIdentityKey = "Y" Then
'    mainQry = mainQry + " , [NPI] "
'20220725
    If flgNewRecsWithDifferentNPIGetIdentityKey = "Y" Then
        If UCase(flgExportBothNPIs) = "Y" Then
            mainQry = mainQry + " , [85_NPI] , [82_NPI] "
        Else
            mainQry = mainQry + " , [NPI] "
        End If
    End If
'20220725 - end
End If

If flgNewRecsWithDifferentOfficeGetIdentityKey = "Y" Then
    mainQry = mainQry + " , [BLI_Office_Key] "
End If

mainQry = mainQry + " ) " & _
          " and not exists (Select * from " & STRCLIENT_CODE & ".dbo.EDI_Providers c where a.BLI_ID = c.BLI_ID "

If flgNewRecsWithDifferentTinGetIdentityKey = "Y" Then
    mainQry = mainQry + " and a.[85_SSN_TIN]= c.[85_SSN_TIN] "
End If

If flgNewRecsWithDifferentNPIGetIdentityKey = "Y" Then
    If UCase(flgExportBothNPIs) = "Y" Then
        mainQry = mainQry + " and a.[85_NPI] = c.[NPI85] and a.[82_NPI] = c.[NPI82] "
    Else
        mainQry = mainQry + " and a.[NPI] = c.[NPI] "
    End If
End If

If flgNewRecsWithDifferentOfficeGetIdentityKey = "Y" Then
    mainQry = mainQry + " and a.BLI_Office_Key = c.bli_office_key "
End If

mainQry = mainQry + " ) AND BLI_ID NOT LIKE '* BLIerror *' "
'20220725
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'shConn.Execute "UPDATE a set match_prv='1' From " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers a Where a.BLI_Key = (Select max(BLI_Key) from " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers  b where a.BLI_ID = b.BLI_ID
'and a.[85_SSN_TIN] = b.[85_SSN_TIN]
'and a.BLI_Office_Key = b.bli_office_key
'and a.NPI = b.NPI
'group by BLI_ID, [85_SSN_TIN], BLI_Office_Key)
'and not exists (Select * from  " & STRCLIENT_CODE & ".dbo.EDI_Providers c where a.BLI_ID = c.BLI_ID
'and a.[85_SSN_TIN]= c.[85_SSN_TIN]
'and a.BLI_Office_Key = c.bli_office_key) AND BLI_ID NOT LIKE '* BLIerror *' "
'20200929
Else
'20201006 - we wont need this one below - should put in a flag around it so it doesnt get hit but we can keep it for older clients.
shConn.Execute "UPDATE a set match_prv='1' From " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers a Where a.BLI_Key = (Select max(BLI_Key) from " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers  b where a.BLI_ID = b.BLI_ID ) and not exists (Select * from  " & STRCLIENT_CODE & ".dbo.EDI_Providers c where a.BLI_ID = c.BLI_ID ) AND BLI_ID NOT LIKE '* BLIerror *' "
End If

End If '20150309

'mainQry =     "UPDATE a set match_prv='1' From " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers a Where a.BLI_Key = (Select max(BLI_Key) from " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers  b where a.BLI_ID = b.BLI_ID group by BLI_ID) and not exists (Select * from  " & STRCLIENT_CODE & ".dbo.EDI_Providers c where a.BLI_ID = c.BLI_ID ) AND BLI_ID NOT LIKE '* BLIerror *' "
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)

End Function

Function Secondary_insert_Dup_PPO()

'20130613 - added from KYH: And (flgCreate_Dup_Office_Rec <> "Y" And flgCreate_Dup_Office_Rec <> "y")
If (flgPPO_Routing = "Y" Or flgPPO_Routing = "y") And (flgCreate_Dup_Office_Rec <> "Y" And flgCreate_Dup_Office_Rec <> "y") Then
Else
'20120615 - need to put " & STRCLIENT_CODE & ".dbo. in front of Secondary_EDI_Providers
'use alias of s.field name.

'--20200925 - we will have to adjust this to include our additional field of [BLI_Office_Key] if we are using it.  It will be one of the flags that we set for release if different office
'--I've added it in for this test, leaving the break point so we know.

If flgEnhancedClient = "Y" Then
    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9, [BLI_Office_Key], [BLI_Private_Key] ) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.Spec_Code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, a.Effective_Date, " & _
    "a.Termination_Date, PPO_Xref.Dup_PPO, a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, '0',  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.REF_D9, a.[BLI_Office_Key], a.[BLI_Private_Key] " & _
    "From " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers a join PPO_Xref on a.original_ppo = surehit.dbo.ppo_xref.inbound_PPO_Code and '" & STRCLIENT_CODE & "' = ppo_xref.Client_Code where (PPO_Xref.Dup_PPO is not null and len(ltrim(rtrim(PPO_Xref.Dup_PPO))) <> 0)"
Else
    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9 ) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.Spec_Code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, a.Effective_Date, " & _
    "a.Termination_Date, PPO_Xref.Dup_PPO, a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, '0',  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.REF_D9 " & _
    "From " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers a join PPO_Xref on a.original_ppo = surehit.dbo.ppo_xref.inbound_PPO_Code and '" & STRCLIENT_CODE & "' = ppo_xref.Client_Code where (PPO_Xref.Dup_PPO is not null and len(ltrim(rtrim(PPO_Xref.Dup_PPO))) <> 0)"
End If
'20170706 - changing the above to use the original_ppo rather than the value we are pulling in from the table in the "Original_PPO" field
'"a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, PPO_Xref.Dup_PPO, a.RefF8, a.RefEI, a.RefSY,  "
'to
'"a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  "
'20170706 - end


'20130118 - changed from this below
'"From " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers a join PPO_Xref on a.original_ppo = surehit.dbo.ppo_xref.inbound_PPO_Code and '" & STRCLIENT_CODE & "' = ppo_xref.Client_Code where PPO_Xref.Dup_PPO is not null "

'"From Secondary_EDI_Providers Where Secondary_EDI_Providers.PPO_code in('PPI','INP')"
'"Secondary_EDI_Providers.NPI, Secondary_EDI_Providers.PPO_Plan, Secondary_EDI_Providers.pricing, Secondary_EDI_Providers.panel, Secondary_EDI_Providers.sched, Secondary_EDI_Providers.dtype, Secondary_EDI_Providers.drate, Secondary_EDI_Providers.contract, Secondary_EDI_Providers.contract2, Secondary_EDI_Providers.contract_style, Secondary_EDI_Providers.Release_Flag, Secondary_EDI_Providers.Lookup_Result, Secondary_EDI_Providers.PPO_Sent, Secondary_EDI_Providers.Match_Date, Secondary_EDI_Providers.Match_File, Secondary_EDI_Providers.Match_Net, Secondary_EDI_Providers.Match_PRV,  " & _
'
'we need to select all recs from secondary where secondary.Original_PPO join PPO_Xref
'on s.original_ppo = x.inbound_ppo_code and STRCLIENT_CODE = x.client_code

'20201013 - got an error with ShastaAdmin
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'end doing it
'end DJS - 20090625 logic

'******************* end DJS - 20100201 logic move ********************
End If

'20140507 - for ALX_CYP053 - not sure if this is still needed as it's 5 years old...
'20100831 - p.m. - now Cory says to leave this in, just not checking nonpar....
'20100831 - djs - per call w/ Cory and Gerard, C says to remove the TRI tin matching logic now.
'If it comes in as TRI, let it ride.
If flgTinXref = "Y" Then
    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.Spec_Code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '20070101', " & _
    "a.Termination_Date, 'TRI', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'BLI_TRI', a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent " & _
    "From " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers a, Tin_Xref Where (a.BLI_ID not like ('I%')) and a.[85_ssn_tin] = Tin_Xref.TIN and (a.PPO_Code <> 'TRI' and a.PPO_Code not like ('TRIN%'))"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
End If
'20140507 - end

End Function
Function Place_of_Service_Lookup()
'20141014 - this is for Pekin (for now), based on Place of Service
If UCase(flgPlaceOfServiceLookup) = "Y" Then
'Stop
'20150116 - note from Gerard
'The logic for these 5 PPOs is as follows:
'
'               If Place of Service (POS) is '11',
'                   match the claim data from 85_ssn_tin on the claim to the PPO data in Grandslam.
'                   Then, match  the first 10 characters from the nm1_fa or nm1_77 field
'                   to the first 10 characters of the prv_addr1 field in Grandslam.
'                   If you have a match, copy the PPO acronym, effective date, contract, etc..
'                   from Grandslam into the provider load record.

'               20150123 - correction
'               if POS is '11'
'               we will match on TIN, NPI (82, else 85 if no 82), 77_addr (copy 85_addr to 77 if no 77)
'
'               Else
'
'               match the claim data from 85_ssn_tin on the claim to the PPO data in Grandslam.  .
'               If you have a match, copy the PPO acronym, effective date, contract, etc..
'               from Grandslam into the provider load record.
'               **** there may be several  records that match so you should choose the record
'               with the earliest effective date with no term date ****
'
'               20150123 - correction
'               if POS <> '11'
'               we will match on TIN, NPI (82, else 85 if no 82)
'
'               Find out the segment on the 837 that contains POS.  Please verify that field with Joel.
'
'20150116 - end note from Gerard

'we are storing the value in the "Sub_Type" field.

'we are doing a lookup to get outside info for fee scheds/contracts
'for testing we are looking to grandslam.ztest.dbo.All_Providers_PKN_POS
'PKN_POS_Conn
'for example:  QHS_Lookup
Call Pekin_CVH_Lookup
Call Pekin_NCH_Lookup
Call Pekin_HOW_Lookup
Call Pekin_QCH_Lookup
'20150714 - this was in on 20150403, then was out, putting back in now.
Call Pekin_EICH_Lookup

'20150130
mainQry = "delete from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers " & _
          "where " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.PPO_Code = 'NonPar' and " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.[bli_key] in ( " & _
          "select bli_key from " & STRCLIENT_CODE & ".dbo.secondary_EDI_providers where " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers.ppo_code <> 'NonPar' ) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)


Call CreateBLI


'20120813 - lets make this flag driven
'    If flgReleaseNonParIfPar = "N" Then
'    mainQry = "Delete from " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers WHERE (" & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.BLI_ID IN " & _
'              "(SELECT " & STRCLIENT_CODE & ".dbo.EDI_Networks.BLI_ID " & _
'              "FROM " & STRCLIENT_CODE & ".dbo.EDI_Networks INNER JOIN " & _
'              "PPO_Xref AS s ON " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.PPO_Code = s.Inbound_PPo_code " & _
'              "WHERE (s.OutBound_PPo_code IS NULL) OR (s.OutBound_PPo_code IN ('', ' ')) " & _
'              "AND (s.Client_Code = " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.Client_code))) "
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'    End If
'20120813 - end flag driven

    End If

End Function
Function Place_of_Service_Lookup_inbound()
'20141014 - this is for Pekin (for now), based on Place of Service
If UCase(flgPlaceOfServiceLookup) = "Y" Then
'Stop
'20150116 - note from Gerard
'The logic for these 5 PPOs is as follows:
'
'               If Place of Service (POS) is '11',
'                   match the claim data from 85_ssn_tin on the claim to the PPO data in Grandslam.
'                   Then, match  the first 10 characters from the nm1_fa or nm1_77 field
'                   to the first 10 characters of the prv_addr1 field in Grandslam.
'                   If you have a match, copy the PPO acronym, effective date, contract, etc..
'                   from Grandslam into the provider load record.

'               20150123 - correction
'               if POS is '11'
'               we will match on TIN, NPI (82, else 85 if no 82), 77_addr (copy 85_addr to 77 if no 77)
'
'               Else
'
'               match the claim data from 85_ssn_tin on the claim to the PPO data in Grandslam.  .
'               If you have a match, copy the PPO acronym, effective date, contract, etc..
'               from Grandslam into the provider load record.
'               **** there may be several  records that match so you should choose the record
'               with the earliest effective date with no term date ****
'
'               20150123 - correction
'               if POS <> '11'
'               we will match on TIN, NPI (82, else 85 if no 82)
'
'               Find out the segment on the 837 that contains POS.  Please verify that field with Joel.
'
'20150116 - end note from Gerard

'we are storing the value in the "Sub_Type" field.

'we are doing a lookup to get outside info for fee scheds/contracts
'for testing we are looking to grandslam.ztest.dbo.All_Providers_PKN_POS
'PKN_POS_Conn
'for example:  QHS_Lookup
    mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

Call Pekin_CVH_Lookup_inbound
Call Pekin_NCH_Lookup_inbound
Call Pekin_HOW_Lookup_inbound
Call Pekin_QCH_Lookup_inbound
'20150714 - this was in on 20150403, then was out, putting back in now.
Call Pekin_EICH_Lookup_inbound

mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20150130
mainQry = "delete from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.PPO_Code = 'NonPar' and " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_key] in ( " & _
          "select bli_key from " & STRCLIENT_CODE & ".dbo.inbound_EDI_providers where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code <> 'NonPar' ) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)


'Call CreateBLI


'20120813 - lets make this flag driven
'    If flgReleaseNonParIfPar = "N" Then
'    mainQry = "Delete from " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers WHERE (" & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.BLI_ID IN " & _
'              "(SELECT " & STRCLIENT_CODE & ".dbo.EDI_Networks.BLI_ID " & _
'              "FROM " & STRCLIENT_CODE & ".dbo.EDI_Networks INNER JOIN " & _
'              "PPO_Xref AS s ON " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.PPO_Code = s.Inbound_PPo_code " & _
'              "WHERE (s.OutBound_PPo_code IS NULL) OR (s.OutBound_PPo_code IN ('', ' ')) " & _
'              "AND (s.Client_Code = " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.Client_code))) "
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'    End If
'20120813 - end flag driven

    End If

End Function

Function Pekin_CVH_Lookup()
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset

If npConn.State = adStateOpen Then npConn.Close
Call PKN_POS_Conn_CVH

'check <> 11
    If GOVTIN.State = adStateOpen Then GOVTIN.Close
'select PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.[ASI_PTType]
'Call PKN_POS_Conn

    mainQry = "select distinct [85_SSN_TIN], [NPI] " & _
    "from " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers "

    GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic

    While Not GOVTIN.EOF
    If GOV_Values.State = adStateOpen Then GOV_Values.Close

    mainQry = "select top 1 Upper(CVH.dbo.All_Providers.PRV_Contract), CVH.dbo.All_Providers.PRV_eff_date, CVH.dbo.All_Providers.PRV_Addr1 " & _
    "from CVH.dbo.All_Providers " & _
    "where CVH.dbo.All_Providers.[PRV_TIN] = '" & GOVTIN(0) & "' and " & _
    "CVH.dbo.All_Providers.[PRV_NPI] = '" & GOVTIN(1) & "'"

    GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic

        If Not GOV_Values.EOF Then

            If Len(GOV_Values(0)) > 7 Then
            mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "',a.Termination_Date,  " & _
                "'CVCH', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'CVCH', a.RefF8, a.RefEI, a.RefSY,  " & _
                "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(0) & "',7), right('" & GOV_Values(0) & "',len('" & GOV_Values(0) & "') - 7), 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                "FROM " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers a " & _
                "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and a.NPI = '" & GOVTIN(1) & "' and len('" & GOV_Values(0) & "') > 7 and a.Sub_Type <> '11' and a.PPO_Code = 'NonPar' "

                x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If

             If Len(GOV_Values(0)) <= 7 Then
                mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "' ,a.Termination_Date,  " & _
                "'CVCH', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'CVCH', a.RefF8, a.RefEI, a.RefSY,  " & _
                "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(0) & "',7), a.contract2, 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                "FROM " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers a " & _
                "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and a.NPI = '" & GOVTIN(1) & "' and len('" & GOV_Values(0) & "') <= 7 and a.Sub_Type <> '11' and a.PPO_Code = 'NonPar' "

                x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If
          End If

        GOVTIN.MoveNext
        Wend

'check = 11

If GOVTIN.State = adStateOpen Then GOVTIN.Close
'select PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.[ASI_PTType]
'Call PKN_POS_Conn

    mainQry = "select distinct [85_SSN_TIN], [NPI], ZP4_Addr1_FA  " & _
    "from " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers "

    GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic

    While Not GOVTIN.EOF
    If GOV_Values.State = adStateOpen Then GOV_Values.Close

    mainQry = "select top 1 Upper(CVH.dbo.All_Providers.PRV_Contract), CVH.dbo.All_Providers.PRV_eff_date, CVH.dbo.All_Providers.PRV_Addr1 " & _
    "from CVH.dbo.All_Providers " & _
    "where CVH.dbo.All_Providers.[PRV_TIN] = '" & GOVTIN(0) & "' and " & _
    "CVH.dbo.All_Providers.[PRV_NPI] = '" & GOVTIN(1) & "' and " & _
    "left(CVH.dbo.All_Providers.[PRV_Addr1],10) = left('" & GOVTIN(2) & "',10)"

    GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic

        If Not GOV_Values.EOF Then


        'Stop
        'match on TIN and Addr
            If Len(GOV_Values(0)) > 7 Then
            mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "',a.Termination_Date,  " & _
                "'CVCH', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'CVCH', a.RefF8, a.RefEI, a.RefSY,  " & _
                "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(0) & "',7), right('" & GOV_Values(0) & "',len('" & GOV_Values(0) & "') - 7), 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                "FROM " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers a " & _
                "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and a.NPI = '" & GOVTIN(1) & "' and left('" & GOVTIN(2) & "',10) = left(a.ZP4_Addr1_FA,10) and len('" & GOV_Values(0) & "') > 7 and a.Sub_Type = '11' and a.PPO_Code = 'NonPar' "
'AND left(inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10)

                x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If
        'what if its less than 7??

            'match on TIN and Addr
            If Len(GOV_Values(0)) <= 7 Then
            mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "',a.Termination_Date,  " & _
                "'CVCH', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'CVCH', a.RefF8, a.RefEI, a.RefSY,  " & _
                "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(0) & "',7), a.contract2, 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                "FROM " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers a " & _
                "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and a.NPI = '" & GOVTIN(1) & "' and left('" & GOVTIN(2) & "',10) = left(a.ZP4_Addr1_FA,10) and len('" & GOV_Values(0) & "') <= 7 and a.Sub_Type = '11' and a.PPO_Code = 'NonPar' "
'AND left(inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10)

                x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If
        End If

        GOVTIN.MoveNext
        Wend
        '20140219 - end if
End Function
Function Pekin_CVH_Lookup_inbound()
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset

If npConn.State = adStateOpen Then npConn.Close
Call PKN_POS_Conn_CVH

'check <> 11
    If GOVTIN.State = adStateOpen Then GOVTIN.Close
'select PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.[ASI_PTType]
'Call PKN_POS_Conn

    mainQry = "select distinct [85_SSN_TIN], [NPI] " & _
    "from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers "

    GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic

    While Not GOVTIN.EOF
    If GOV_Values.State = adStateOpen Then GOV_Values.Close

    mainQry = "select top 1 Upper(CVH.dbo.All_Providers.PRV_Contract), CVH.dbo.All_Providers.PRV_eff_date, CVH.dbo.All_Providers.PRV_Addr1 " & _
    "from CVH.dbo.All_Providers " & _
    "where CVH.dbo.All_Providers.[PRV_TIN] = '" & GOVTIN(0) & "' and " & _
    "CVH.dbo.All_Providers.[PRV_NPI] = '" & GOVTIN(1) & "'"

    GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic

        If Not GOV_Values.EOF Then

            If Len(GOV_Values(0)) > 7 Then
            mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
                "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, net_pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "',a.Termination_Date,  " & _
                "'CVCH', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                "a.Client_code, a.In_file, a.net_pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'CVCH', a.RefF8, a.RefEI, a.RefSY,  " & _
                "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(0) & "',7), right('" & GOV_Values(0) & "',len('" & GOV_Values(0) & "') - 7), 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                "FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers a " & _
                "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and a.NPI = '" & GOVTIN(1) & "' and len('" & GOV_Values(0) & "') > 7 and a.Sub_Type <> '11' and a.PPO_Code = 'NonPar' "

                x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If

             If Len(GOV_Values(0)) <= 7 Then
                mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
                "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, net_pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "' ,a.Termination_Date,  " & _
                "'CVCH', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                "a.Client_code, a.In_file, a.net_pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'CVCH', a.RefF8, a.RefEI, a.RefSY,  " & _
                "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(0) & "',7), a.contract2, 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                "FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers a " & _
                "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and a.NPI = '" & GOVTIN(1) & "' and len('" & GOV_Values(0) & "') <= 7 and a.Sub_Type <> '11' and a.PPO_Code = 'NonPar' "

                x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If
          End If

        GOVTIN.MoveNext
        Wend

'check = 11

If GOVTIN.State = adStateOpen Then GOVTIN.Close
'select PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.[ASI_PTType]
'Call PKN_POS_Conn

    mainQry = "select distinct [85_SSN_TIN], [NPI], ZP4_Addr1_FA  " & _
    "from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers "

    GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic

    While Not GOVTIN.EOF
    If GOV_Values.State = adStateOpen Then GOV_Values.Close

    mainQry = "select top 1 Upper(CVH.dbo.All_Providers.PRV_Contract), CVH.dbo.All_Providers.PRV_eff_date, CVH.dbo.All_Providers.PRV_Addr1 " & _
    "from CVH.dbo.All_Providers " & _
    "where CVH.dbo.All_Providers.[PRV_TIN] = '" & GOVTIN(0) & "' and " & _
    "CVH.dbo.All_Providers.[PRV_NPI] = '" & GOVTIN(1) & "' and " & _
    "left(CVH.dbo.All_Providers.[PRV_Addr1],10) = left('" & GOVTIN(2) & "',10)"

    GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic

        If Not GOV_Values.EOF Then


        'Stop
        'match on TIN and Addr
            If Len(GOV_Values(0)) > 7 Then
            mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
                "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, net_pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "',a.Termination_Date,  " & _
                "'CVCH', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                "a.Client_code, a.In_file, a.net_pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'CVCH', a.RefF8, a.RefEI, a.RefSY,  " & _
                "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(0) & "',7), right('" & GOV_Values(0) & "',len('" & GOV_Values(0) & "') - 7), 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                "FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers a " & _
                "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and a.NPI = '" & GOVTIN(1) & "' and left('" & GOVTIN(2) & "',10) = left(a.ZP4_Addr1_FA,10) and len('" & GOV_Values(0) & "') > 7 and a.Sub_Type = '11' and a.PPO_Code = 'NonPar' "
'AND left(inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10)

                x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If
        'what if its less than 7??

            'match on TIN and Addr
            If Len(GOV_Values(0)) <= 7 Then
            mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
                "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, net_pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "',a.Termination_Date,  " & _
                "'CVCH', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                "a.Client_code, a.In_file, a.net_pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'CVCH', a.RefF8, a.RefEI, a.RefSY,  " & _
                "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(0) & "',7), a.contract2, 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                "FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers a " & _
                "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and a.NPI = '" & GOVTIN(1) & "' and left('" & GOVTIN(2) & "',10) = left(a.ZP4_Addr1_FA,10) and len('" & GOV_Values(0) & "') <= 7 and a.Sub_Type = '11' and a.PPO_Code = 'NonPar' "
'AND left(inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10)

                x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If
        End If

        GOVTIN.MoveNext
        Wend
        '20140219 - end if
End Function
Function Pekin_NCH_Lookup()
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset

If npConn.State = adStateOpen Then npConn.Close
Call PKN_POS_Conn_NCH

'check <> 11
    If GOVTIN.State = adStateOpen Then GOVTIN.Close
'select PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.[ASI_PTType]
'Call PKN_POS_Conn

    mainQry = "select distinct [85_SSN_TIN], [NPI] " & _
    "from " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers "

    GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic

    While Not GOVTIN.EOF
    If GOV_Values.State = adStateOpen Then GOV_Values.Close

    mainQry = "select top 1 Upper(NCH.dbo.All_Providers.PRV_Contract), NCH.dbo.All_Providers.PRV_eff_date, NCH.dbo.All_Providers.PRV_Addr1 " & _
    "from NCH.dbo.All_Providers " & _
    "where NCH.dbo.All_Providers.[PRV_TIN] = '" & GOVTIN(0) & "' and " & _
    "NCH.dbo.All_Providers.[PRV_NPI] = '" & GOVTIN(1) & "'"

    GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic

        If Not GOV_Values.EOF Then

            If Len(GOV_Values(0)) > 7 Then
            mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "',a.Termination_Date,  " & _
                "'NICH', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'NICH', a.RefF8, a.RefEI, a.RefSY,  " & _
                "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(0) & "',7), right('" & GOV_Values(0) & "',len('" & GOV_Values(0) & "') - 7), 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                "FROM " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers a " & _
                "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and a.NPI = '" & GOVTIN(1) & "' and len('" & GOV_Values(0) & "') > 7 and a.Sub_Type <> '11' and a.PPO_Code = 'NonPar' "

                x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If

             If Len(GOV_Values(0)) <= 7 Then
                mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "' ,a.Termination_Date,  " & _
                "'NICH', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'NICH', a.RefF8, a.RefEI, a.RefSY,  " & _
                "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(0) & "',7), a.contract2, 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                "FROM " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers a " & _
                "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and a.NPI = '" & GOVTIN(1) & "' and len('" & GOV_Values(0) & "') <= 7 and a.Sub_Type <> '11' and a.PPO_Code = 'NonPar' "

                x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If
          End If

        GOVTIN.MoveNext
        Wend

'check = 11

If GOVTIN.State = adStateOpen Then GOVTIN.Close
'select PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.[ASI_PTType]
'Call PKN_POS_Conn

    mainQry = "select distinct [85_SSN_TIN], [NPI], ZP4_Addr1_FA  " & _
    "from " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers "

    GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic

    While Not GOVTIN.EOF
    If GOV_Values.State = adStateOpen Then GOV_Values.Close

    mainQry = "select top 1 Upper(NCH.dbo.All_Providers.PRV_Contract), NCH.dbo.All_Providers.PRV_eff_date, NCH.dbo.All_Providers.PRV_Addr1 " & _
    "from NCH.dbo.All_Providers " & _
    "where NCH.dbo.All_Providers.[PRV_TIN] = '" & GOVTIN(0) & "' and " & _
    "NCH.dbo.All_Providers.[PRV_NPI] = '" & GOVTIN(1) & "' and " & _
    "left(NCH.dbo.All_Providers.[PRV_Addr1],10) = left('" & GOVTIN(2) & "',10)"

    GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic

        If Not GOV_Values.EOF Then


        'Stop
        'match on TIN and Addr
            If Len(GOV_Values(0)) > 7 Then
            mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "',a.Termination_Date,  " & _
                "'NICH', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'NICH', a.RefF8, a.RefEI, a.RefSY,  " & _
                "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(0) & "',7), right('" & GOV_Values(0) & "',len('" & GOV_Values(0) & "') - 7), 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                "FROM " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers a " & _
                "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and a.NPI = '" & GOVTIN(1) & "' and left('" & GOVTIN(2) & "',10) = left(a.ZP4_Addr1_FA,10) and len('" & GOV_Values(0) & "') > 7 and a.Sub_Type = '11' and a.PPO_Code = 'NonPar' "
'AND left(inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10)

                x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If
        'what if its less than 7??

            'match on TIN and Addr
            If Len(GOV_Values(0)) <= 7 Then
            mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "',a.Termination_Date,  " & _
                "'NICH', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'NICH', a.RefF8, a.RefEI, a.RefSY,  " & _
                "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(0) & "',7), a.contract2, 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                "FROM " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers a " & _
                "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and a.NPI = '" & GOVTIN(1) & "' and left('" & GOVTIN(2) & "',10) = left(a.ZP4_Addr1_FA,10) and len('" & GOV_Values(0) & "') <= 7 and a.Sub_Type = '11' and a.PPO_Code = 'NonPar' "
'AND left(inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10)

                x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If
        End If

        GOVTIN.MoveNext
        Wend
        '20140219 - end if
End Function
Function Pekin_NCH_Lookup_inbound()
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset

If npConn.State = adStateOpen Then npConn.Close
Call PKN_POS_Conn_NCH

'check <> 11
    If GOVTIN.State = adStateOpen Then GOVTIN.Close
'select PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.[ASI_PTType]
'Call PKN_POS_Conn

    mainQry = "select distinct [85_SSN_TIN], [NPI] " & _
    "from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers "

    GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic

    While Not GOVTIN.EOF
    If GOV_Values.State = adStateOpen Then GOV_Values.Close

    mainQry = "select top 1 Upper(NCH.dbo.All_Providers.PRV_Contract), NCH.dbo.All_Providers.PRV_eff_date, NCH.dbo.All_Providers.PRV_Addr1 " & _
    "from NCH.dbo.All_Providers " & _
    "where NCH.dbo.All_Providers.[PRV_TIN] = '" & GOVTIN(0) & "' and " & _
    "NCH.dbo.All_Providers.[PRV_NPI] = '" & GOVTIN(1) & "'"

    GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic

        If Not GOV_Values.EOF Then

            If Len(GOV_Values(0)) > 7 Then
            mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
                "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, net_pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "',a.Termination_Date,  " & _
                "'NICH', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                "a.Client_code, a.In_file, a.net_pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'NICH', a.RefF8, a.RefEI, a.RefSY,  " & _
                "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(0) & "',7), right('" & GOV_Values(0) & "',len('" & GOV_Values(0) & "') - 7), 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                "FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers a " & _
                "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and a.NPI = '" & GOVTIN(1) & "' and len('" & GOV_Values(0) & "') > 7 and a.Sub_Type <> '11' and a.PPO_Code = 'NonPar' "

                x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If

             If Len(GOV_Values(0)) <= 7 Then
                mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
                "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, net_pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "' ,a.Termination_Date,  " & _
                "'NICH', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                "a.Client_code, a.In_file, a.net_pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'NICH', a.RefF8, a.RefEI, a.RefSY,  " & _
                "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(0) & "',7), a.contract2, 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                "FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers a " & _
                "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and a.NPI = '" & GOVTIN(1) & "' and len('" & GOV_Values(0) & "') <= 7 and a.Sub_Type <> '11' and a.PPO_Code = 'NonPar' "

                x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If
          End If

        GOVTIN.MoveNext
        Wend

'check = 11

If GOVTIN.State = adStateOpen Then GOVTIN.Close
'select PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.[ASI_PTType]
'Call PKN_POS_Conn

    mainQry = "select distinct [85_SSN_TIN], [NPI], ZP4_Addr1_FA  " & _
    "from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers "

    GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic

    While Not GOVTIN.EOF
    If GOV_Values.State = adStateOpen Then GOV_Values.Close

    mainQry = "select top 1 Upper(NCH.dbo.All_Providers.PRV_Contract), NCH.dbo.All_Providers.PRV_eff_date, NCH.dbo.All_Providers.PRV_Addr1 " & _
    "from NCH.dbo.All_Providers " & _
    "where NCH.dbo.All_Providers.[PRV_TIN] = '" & GOVTIN(0) & "' and " & _
    "NCH.dbo.All_Providers.[PRV_NPI] = '" & GOVTIN(1) & "' and " & _
    "left(NCH.dbo.All_Providers.[PRV_Addr1],10) = left('" & GOVTIN(2) & "',10)"

    GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic

        If Not GOV_Values.EOF Then


        'Stop
        'match on TIN and Addr
            If Len(GOV_Values(0)) > 7 Then
            mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
                "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, net_pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "',a.Termination_Date,  " & _
                "'NICH', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                "a.Client_code, a.In_file, a.net_pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'NICH', a.RefF8, a.RefEI, a.RefSY,  " & _
                "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(0) & "',7), right('" & GOV_Values(0) & "',len('" & GOV_Values(0) & "') - 7), 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                "FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers a " & _
                "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and a.NPI = '" & GOVTIN(1) & "' and left('" & GOVTIN(2) & "',10) = left(a.ZP4_Addr1_FA,10) and len('" & GOV_Values(0) & "') > 7 and a.Sub_Type = '11' and a.PPO_Code = 'NonPar' "
'AND left(inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10)

                x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If
        'what if its less than 7??

            'match on TIN and Addr
            If Len(GOV_Values(0)) <= 7 Then
            mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
                "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, net_pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "',a.Termination_Date,  " & _
                "'NICH', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                "a.Client_code, a.In_file, a.net_pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'NICH', a.RefF8, a.RefEI, a.RefSY,  " & _
                "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(0) & "',7), a.contract2, 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                "FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers a " & _
                "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and a.NPI = '" & GOVTIN(1) & "' and left('" & GOVTIN(2) & "',10) = left(a.ZP4_Addr1_FA,10) and len('" & GOV_Values(0) & "') <= 7 and a.Sub_Type = '11' and a.PPO_Code = 'NonPar' "
'AND left(inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10)

                x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If
        End If

        GOVTIN.MoveNext
        Wend
        '20140219 - end if
End Function
Function Pekin_HOW_Lookup()
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset

If npConn.State = adStateOpen Then npConn.Close
Call PKN_POS_Conn_HOW

'check <> 11
    If GOVTIN.State = adStateOpen Then GOVTIN.Close
'select PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.[ASI_PTType]
'Call PKN_POS_Conn

    mainQry = "select distinct [85_SSN_TIN], [NPI] " & _
    "from " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers "

    GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic

    While Not GOVTIN.EOF
    If GOV_Values.State = adStateOpen Then GOV_Values.Close

    mainQry = "select top 1 Upper(HOW.dbo.All_Providers.PRV_Contract), HOW.dbo.All_Providers.PRV_eff_date, HOW.dbo.All_Providers.PRV_Addr1 " & _
    "from HOW.dbo.All_Providers " & _
    "where HOW.dbo.All_Providers.[PRV_TIN] = '" & GOVTIN(0) & "' and " & _
    "HOW.dbo.All_Providers.[PRV_NPI] = '" & GOVTIN(1) & "'"

    GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic

        If Not GOV_Values.EOF Then

            If Len(GOV_Values(0)) > 7 Then
            mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "',a.Termination_Date,  " & _
                "'HOWI', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'HOWI', a.RefF8, a.RefEI, a.RefSY,  " & _
                "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(0) & "',7), right('" & GOV_Values(0) & "',len('" & GOV_Values(0) & "') - 7), 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                "FROM " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers a " & _
                "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and a.NPI = '" & GOVTIN(1) & "' and len('" & GOV_Values(0) & "') > 7 and a.Sub_Type <> '11' and a.PPO_Code = 'NonPar' "

                x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If

             If Len(GOV_Values(0)) <= 7 Then
                mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "' ,a.Termination_Date,  " & _
                "'HOWI', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'HOWI', a.RefF8, a.RefEI, a.RefSY,  " & _
                "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(0) & "',7), a.contract2, 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                "FROM " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers a " & _
                "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and a.NPI = '" & GOVTIN(1) & "' and len('" & GOV_Values(0) & "') <= 7 and a.Sub_Type <> '11' and a.PPO_Code = 'NonPar' "

                x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If
          End If

        GOVTIN.MoveNext
        Wend

'check = 11

If GOVTIN.State = adStateOpen Then GOVTIN.Close
'select PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.[ASI_PTType]
'Call PKN_POS_Conn

    mainQry = "select distinct [85_SSN_TIN], [NPI], ZP4_Addr1_FA  " & _
    "from " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers "

    GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic

    While Not GOVTIN.EOF
    If GOV_Values.State = adStateOpen Then GOV_Values.Close

    mainQry = "select top 1 Upper(HOW.dbo.All_Providers.PRV_Contract), HOW.dbo.All_Providers.PRV_eff_date, HOW.dbo.All_Providers.PRV_Addr1 " & _
    "from HOW.dbo.All_Providers " & _
    "where HOW.dbo.All_Providers.[PRV_TIN] = '" & GOVTIN(0) & "' and " & _
    "HOW.dbo.All_Providers.[PRV_NPI] = '" & GOVTIN(1) & "' and " & _
    "left(HOW.dbo.All_Providers.[PRV_Addr1],10) = left('" & GOVTIN(2) & "',10)"

    GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic

        If Not GOV_Values.EOF Then


        'Stop
        'match on TIN and Addr
            If Len(GOV_Values(0)) > 7 Then
            mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "',a.Termination_Date,  " & _
                "'HOWI', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'HOWI', a.RefF8, a.RefEI, a.RefSY,  " & _
                "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(0) & "',7), right('" & GOV_Values(0) & "',len('" & GOV_Values(0) & "') - 7), 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                "FROM " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers a " & _
                "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and a.NPI = '" & GOVTIN(1) & "' and left('" & GOVTIN(2) & "',10) = left(a.ZP4_Addr1_FA,10) and len('" & GOV_Values(0) & "') > 7 and a.Sub_Type = '11' and a.PPO_Code = 'NonPar' "
'AND left(inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10)

                x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If
        'what if its less than 7??

            'match on TIN and Addr
            If Len(GOV_Values(0)) <= 7 Then
            mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "',a.Termination_Date,  " & _
                "'HOWI', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'HOWI', a.RefF8, a.RefEI, a.RefSY,  " & _
                "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(0) & "',7), a.contract2, 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                "FROM " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers a " & _
                "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and a.NPI = '" & GOVTIN(1) & "' and left('" & GOVTIN(2) & "',10) = left(a.ZP4_Addr1_FA,10) and len('" & GOV_Values(0) & "') <= 7 and a.Sub_Type = '11' and a.PPO_Code = 'NonPar' "
'AND left(inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10)

                x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If
        End If

        GOVTIN.MoveNext
        Wend
        '20140219 - end if
End Function
Function Pekin_HOW_Lookup_inbound()
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset

If npConn.State = adStateOpen Then npConn.Close
Call PKN_POS_Conn_HOW

'check <> 11
    If GOVTIN.State = adStateOpen Then GOVTIN.Close
'select PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.[ASI_PTType]
'Call PKN_POS_Conn

    mainQry = "select distinct [85_SSN_TIN], [NPI] " & _
    "from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers "

    GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic

    While Not GOVTIN.EOF
    If GOV_Values.State = adStateOpen Then GOV_Values.Close

    mainQry = "select top 1 Upper(HOW.dbo.All_Providers.PRV_Contract), HOW.dbo.All_Providers.PRV_eff_date, HOW.dbo.All_Providers.PRV_Addr1 " & _
    "from HOW.dbo.All_Providers " & _
    "where HOW.dbo.All_Providers.[PRV_TIN] = '" & GOVTIN(0) & "' and " & _
    "HOW.dbo.All_Providers.[PRV_NPI] = '" & GOVTIN(1) & "'"

    GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic

        If Not GOV_Values.EOF Then

            If Len(GOV_Values(0)) > 7 Then
            mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
                "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, net_pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "',a.Termination_Date,  " & _
                "'HOWI', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                "a.Client_code, a.In_file, a.net_pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'HOWI', a.RefF8, a.RefEI, a.RefSY,  " & _
                "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(0) & "',7), right('" & GOV_Values(0) & "',len('" & GOV_Values(0) & "') - 7), 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                "FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers a " & _
                "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and a.NPI = '" & GOVTIN(1) & "' and len('" & GOV_Values(0) & "') > 7 and a.Sub_Type <> '11' and a.PPO_Code = 'NonPar' "

                x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If

             If Len(GOV_Values(0)) <= 7 Then
                mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
                "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, net_pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "' ,a.Termination_Date,  " & _
                "'HOWI', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                "a.Client_code, a.In_file, a.net_pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'HOWI', a.RefF8, a.RefEI, a.RefSY,  " & _
                "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(0) & "',7), a.contract2, 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                "FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers a " & _
                "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and a.NPI = '" & GOVTIN(1) & "' and len('" & GOV_Values(0) & "') <= 7 and a.Sub_Type <> '11' and a.PPO_Code = 'NonPar' "

                x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If
          End If

        GOVTIN.MoveNext
        Wend

'check = 11

If GOVTIN.State = adStateOpen Then GOVTIN.Close
'select PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.[ASI_PTType]
'Call PKN_POS_Conn

    mainQry = "select distinct [85_SSN_TIN], [NPI], ZP4_Addr1_FA  " & _
    "from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers "

    GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic

    While Not GOVTIN.EOF
    If GOV_Values.State = adStateOpen Then GOV_Values.Close

    mainQry = "select top 1 Upper(HOW.dbo.All_Providers.PRV_Contract), HOW.dbo.All_Providers.PRV_eff_date, HOW.dbo.All_Providers.PRV_Addr1 " & _
    "from HOW.dbo.All_Providers " & _
    "where HOW.dbo.All_Providers.[PRV_TIN] = '" & GOVTIN(0) & "' and " & _
    "HOW.dbo.All_Providers.[PRV_NPI] = '" & GOVTIN(1) & "' and " & _
    "left(HOW.dbo.All_Providers.[PRV_Addr1],10) = left('" & GOVTIN(2) & "',10)"

    GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic

        If Not GOV_Values.EOF Then


        'Stop
        'match on TIN and Addr
            If Len(GOV_Values(0)) > 7 Then
            mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
                "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, net_pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "',a.Termination_Date,  " & _
                "'HOWI', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                "a.Client_code, a.In_file, a.net_pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'HOWI', a.RefF8, a.RefEI, a.RefSY,  " & _
                "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(0) & "',7), right('" & GOV_Values(0) & "',len('" & GOV_Values(0) & "') - 7), 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                "FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers a " & _
                "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and a.NPI = '" & GOVTIN(1) & "' and left('" & GOVTIN(2) & "',10) = left(a.ZP4_Addr1_FA,10) and len('" & GOV_Values(0) & "') > 7 and a.Sub_Type = '11' and a.PPO_Code = 'NonPar' "
'AND left(inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10)

                x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If
        'what if its less than 7??

            'match on TIN and Addr
            If Len(GOV_Values(0)) <= 7 Then
            mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
                "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, net_pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "',a.Termination_Date,  " & _
                "'HOWI', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                "a.Client_code, a.In_file, a.net_pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'HOWI', a.RefF8, a.RefEI, a.RefSY,  " & _
                "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(0) & "',7), a.contract2, 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                "FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers a " & _
                "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and a.NPI = '" & GOVTIN(1) & "' and left('" & GOVTIN(2) & "',10) = left(a.ZP4_Addr1_FA,10) and len('" & GOV_Values(0) & "') <= 7 and a.Sub_Type = '11' and a.PPO_Code = 'NonPar' "
'AND left(inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10)

                x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If
        End If

        GOVTIN.MoveNext
        Wend
        '20140219 - end if
End Function
Function Pekin_QCH_Lookup()
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset

If npConn.State = adStateOpen Then npConn.Close
Call PKN_POS_Conn_QCH

'check <> 11
    If GOVTIN.State = adStateOpen Then GOVTIN.Close
'select PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.[ASI_PTType]
'Call PKN_POS_Conn

    mainQry = "select distinct [85_SSN_TIN], [NPI] " & _
    "from " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers "

    GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic

    While Not GOVTIN.EOF
    If GOV_Values.State = adStateOpen Then GOV_Values.Close

    mainQry = "select top 1 Upper(QCH.dbo.All_Providers.PRV_Contract), QCH.dbo.All_Providers.PRV_eff_date, QCH.dbo.All_Providers.PRV_Addr1 " & _
    "from QCH.dbo.All_Providers " & _
    "where QCH.dbo.All_Providers.[PRV_TIN] = '" & GOVTIN(0) & "' and " & _
    "QCH.dbo.All_Providers.[PRV_NPI] = '" & GOVTIN(1) & "'"

    GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic

        If Not GOV_Values.EOF Then

            If Len(GOV_Values(0)) > 7 Then
            mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "',a.Termination_Date,  " & _
                "'QCCH', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'QCCH', a.RefF8, a.RefEI, a.RefSY,  " & _
                "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(0) & "',7), right('" & GOV_Values(0) & "',len('" & GOV_Values(0) & "') - 7), 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                "FROM " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers a " & _
                "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and a.NPI = '" & GOVTIN(1) & "' and len('" & GOV_Values(0) & "') > 7 and a.Sub_Type <> '11' and a.PPO_Code = 'NonPar' "

                x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If

             If Len(GOV_Values(0)) <= 7 Then
                mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "' ,a.Termination_Date,  " & _
                "'QCCH', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'QCCH', a.RefF8, a.RefEI, a.RefSY,  " & _
                "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(0) & "',7), a.contract2, 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                "FROM " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers a " & _
                "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and a.NPI = '" & GOVTIN(1) & "' and len('" & GOV_Values(0) & "') <= 7 and a.Sub_Type <> '11' and a.PPO_Code = 'NonPar' "

                x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If
          End If

        GOVTIN.MoveNext
        Wend

'check = 11

If GOVTIN.State = adStateOpen Then GOVTIN.Close
'select PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.[ASI_PTType]
'Call PKN_POS_Conn

    mainQry = "select distinct [85_SSN_TIN], [NPI], ZP4_Addr1_FA  " & _
    "from " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers "

    GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic

    While Not GOVTIN.EOF
    If GOV_Values.State = adStateOpen Then GOV_Values.Close

    mainQry = "select top 1 Upper(QCH.dbo.All_Providers.PRV_Contract), QCH.dbo.All_Providers.PRV_eff_date, QCH.dbo.All_Providers.PRV_Addr1 " & _
    "from QCH.dbo.All_Providers " & _
    "where QCH.dbo.All_Providers.[PRV_TIN] = '" & GOVTIN(0) & "' and " & _
    "QCH.dbo.All_Providers.[PRV_NPI] = '" & GOVTIN(1) & "' and " & _
    "left(QCH.dbo.All_Providers.[PRV_Addr1],10) = left('" & GOVTIN(2) & "',10)"

    GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic

        If Not GOV_Values.EOF Then


        'Stop
        'match on TIN and Addr
            If Len(GOV_Values(0)) > 7 Then
            mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "',a.Termination_Date,  " & _
                "'QCCH', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'QCCH', a.RefF8, a.RefEI, a.RefSY,  " & _
                "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(0) & "',7), right('" & GOV_Values(0) & "',len('" & GOV_Values(0) & "') - 7), 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                "FROM " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers a " & _
                "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and a.NPI = '" & GOVTIN(1) & "' and left('" & GOVTIN(2) & "',10) = left(a.ZP4_Addr1_FA,10) and len('" & GOV_Values(0) & "') > 7 and a.Sub_Type = '11' and a.PPO_Code = 'NonPar' "
'AND left(inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10)

                x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If
        'what if its less than 7??

            'match on TIN and Addr
            If Len(GOV_Values(0)) <= 7 Then
            mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "',a.Termination_Date,  " & _
                "'QCCH', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'QCCH', a.RefF8, a.RefEI, a.RefSY,  " & _
                "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(0) & "',7), a.contract2, 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                "FROM " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers a " & _
                "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and a.NPI = '" & GOVTIN(1) & "' and left('" & GOVTIN(2) & "',10) = left(a.ZP4_Addr1_FA,10) and len('" & GOV_Values(0) & "') <= 7 and a.Sub_Type = '11' and a.PPO_Code = 'NonPar' "
'AND left(inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10)

                x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If
        End If

        GOVTIN.MoveNext
        Wend
        '20140219 - end if
End Function
Function Pekin_QCH_Lookup_inbound()
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset

If npConn.State = adStateOpen Then npConn.Close
Call PKN_POS_Conn_QCH

'check <> 11
    If GOVTIN.State = adStateOpen Then GOVTIN.Close
'select PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.[ASI_PTType]
'Call PKN_POS_Conn

    mainQry = "select distinct [85_SSN_TIN], [NPI] " & _
    "from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers "

    GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic

    While Not GOVTIN.EOF
    If GOV_Values.State = adStateOpen Then GOV_Values.Close

    mainQry = "select top 1 Upper(QCH.dbo.All_Providers.PRV_Contract), QCH.dbo.All_Providers.PRV_eff_date, QCH.dbo.All_Providers.PRV_Addr1 " & _
    "from QCH.dbo.All_Providers " & _
    "where QCH.dbo.All_Providers.[PRV_TIN] = '" & GOVTIN(0) & "' and " & _
    "QCH.dbo.All_Providers.[PRV_NPI] = '" & GOVTIN(1) & "'"

    GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic

        If Not GOV_Values.EOF Then

            If Len(GOV_Values(0)) > 7 Then
            mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
                "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, net_pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "',a.Termination_Date,  " & _
                "'QCCH', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                "a.Client_code, a.In_file, a.net_pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'QCCH', a.RefF8, a.RefEI, a.RefSY,  " & _
                "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(0) & "',7), right('" & GOV_Values(0) & "',len('" & GOV_Values(0) & "') - 7), 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                "FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers a " & _
                "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and a.NPI = '" & GOVTIN(1) & "' and len('" & GOV_Values(0) & "') > 7 and a.Sub_Type <> '11' and a.PPO_Code = 'NonPar' "

                x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If

             If Len(GOV_Values(0)) <= 7 Then
                mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
                "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, net_pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "' ,a.Termination_Date,  " & _
                "'QCCH', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                "a.Client_code, a.In_file, a.net_pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'QCCH', a.RefF8, a.RefEI, a.RefSY,  " & _
                "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(0) & "',7), a.contract2, 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                "FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers a " & _
                "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and a.NPI = '" & GOVTIN(1) & "' and len('" & GOV_Values(0) & "') <= 7 and a.Sub_Type <> '11' and a.PPO_Code = 'NonPar' "

                x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If
          End If

        GOVTIN.MoveNext
        Wend

'check = 11

If GOVTIN.State = adStateOpen Then GOVTIN.Close
'select PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.[ASI_PTType]
'Call PKN_POS_Conn

    mainQry = "select distinct [85_SSN_TIN], [NPI], ZP4_Addr1_FA  " & _
    "from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers "

    GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic

    While Not GOVTIN.EOF
    If GOV_Values.State = adStateOpen Then GOV_Values.Close

    mainQry = "select top 1 Upper(QCH.dbo.All_Providers.PRV_Contract), QCH.dbo.All_Providers.PRV_eff_date, QCH.dbo.All_Providers.PRV_Addr1 " & _
    "from QCH.dbo.All_Providers " & _
    "where QCH.dbo.All_Providers.[PRV_TIN] = '" & GOVTIN(0) & "' and " & _
    "QCH.dbo.All_Providers.[PRV_NPI] = '" & GOVTIN(1) & "' and " & _
    "left(QCH.dbo.All_Providers.[PRV_Addr1],10) = left('" & GOVTIN(2) & "',10)"

    GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic

        If Not GOV_Values.EOF Then


        'Stop
        'match on TIN and Addr
            If Len(GOV_Values(0)) > 7 Then
            mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
                "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, net_pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "',a.Termination_Date,  " & _
                "'QCCH', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                "a.Client_code, a.In_file, a.net_pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'QCCH', a.RefF8, a.RefEI, a.RefSY,  " & _
                "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(0) & "',7), right('" & GOV_Values(0) & "',len('" & GOV_Values(0) & "') - 7), 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                "FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers a " & _
                "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and a.NPI = '" & GOVTIN(1) & "' and left('" & GOVTIN(2) & "',10) = left(a.ZP4_Addr1_FA,10) and len('" & GOV_Values(0) & "') > 7 and a.Sub_Type = '11' and a.PPO_Code = 'NonPar' "
'AND left(inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10)

                x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If
        'what if its less than 7??

            'match on TIN and Addr
            If Len(GOV_Values(0)) <= 7 Then
            mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
                "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, net_pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "',a.Termination_Date,  " & _
                "'QCCH', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                "a.Client_code, a.In_file, a.net_pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'QCCH', a.RefF8, a.RefEI, a.RefSY,  " & _
                "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(0) & "',7), a.contract2, 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                "FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers a " & _
                "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and a.NPI = '" & GOVTIN(1) & "' and left('" & GOVTIN(2) & "',10) = left(a.ZP4_Addr1_FA,10) and len('" & GOV_Values(0) & "') <= 7 and a.Sub_Type = '11' and a.PPO_Code = 'NonPar' "
'AND left(inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10)

                x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If
        End If

        GOVTIN.MoveNext
        Wend
        '20140219 - end if
End Function
Function Pekin_EICH_Lookup()
'20150714 - this was in the 20150403 program, got removed at some point.  Going back in now.
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset

If npConn.State = adStateOpen Then npConn.Close
Call PKN_POS_Conn_EICH

'check <> 11
    If GOVTIN.State = adStateOpen Then GOVTIN.Close
'select PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.[ASI_PTType]
'Call PKN_POS_Conn

    mainQry = "select distinct [85_SSN_TIN], [NPI] " & _
    "from " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers "
          
    GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
 
    While Not GOVTIN.EOF
    If GOV_Values.State = adStateOpen Then GOV_Values.Close

    mainQry = "select top 1 Upper(ECH.dbo.All_Providers.PRV_Contract), ECH.dbo.All_Providers.PRV_eff_date, ECH.dbo.All_Providers.PRV_Addr1 " & _
    "from ECH.dbo.All_Providers " & _
    "where ECH.dbo.All_Providers.[PRV_TIN] = '" & GOVTIN(0) & "' and " & _
    "ECH.dbo.All_Providers.[PRV_NPI] = '" & GOVTIN(1) & "'"
          
    GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic

        If Not GOV_Values.EOF Then

            If Len(GOV_Values(0)) > 7 Then
            mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "',a.Termination_Date,  " & _
                "'EICH', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'EICH', a.RefF8, a.RefEI, a.RefSY,  " & _
                "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(0) & "',7), right('" & GOV_Values(0) & "',len('" & GOV_Values(0) & "') - 7), 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                "FROM " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers a " & _
                "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and a.NPI = '" & GOVTIN(1) & "' and len('" & GOV_Values(0) & "') > 7 and a.Sub_Type <> '11' and a.PPO_Code = 'NonPar' "

                x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If
            
             If Len(GOV_Values(0)) <= 7 Then
                mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "' ,a.Termination_Date,  " & _
                "'EICH', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'EICH', a.RefF8, a.RefEI, a.RefSY,  " & _
                "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(0) & "',7), a.contract2, 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                "FROM " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers a " & _
                "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and a.NPI = '" & GOVTIN(1) & "' and len('" & GOV_Values(0) & "') <= 7 and a.Sub_Type <> '11' and a.PPO_Code = 'NonPar' "

                x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If
          End If

        GOVTIN.MoveNext
        Wend
            
'check = 11

If GOVTIN.State = adStateOpen Then GOVTIN.Close
'select PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.[ASI_PTType]
'Call PKN_POS_Conn

    mainQry = "select distinct [85_SSN_TIN], [NPI], ZP4_Addr1_FA  " & _
    "from " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers "
          
    GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
 
    While Not GOVTIN.EOF
    If GOV_Values.State = adStateOpen Then GOV_Values.Close

    mainQry = "select top 1 Upper(ECH.dbo.All_Providers.PRV_Contract), ECH.dbo.All_Providers.PRV_eff_date, ECH.dbo.All_Providers.PRV_Addr1 " & _
    "from ECH.dbo.All_Providers " & _
    "where ECH.dbo.All_Providers.[PRV_TIN] = '" & GOVTIN(0) & "' and " & _
    "ECH.dbo.All_Providers.[PRV_NPI] = '" & GOVTIN(1) & "' and " & _
    "left(ECH.dbo.All_Providers.[PRV_Addr1],10) = left('" & GOVTIN(2) & "',10)"
          
    GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic

        If Not GOV_Values.EOF Then
        

        'Stop
        'match on TIN and Addr
            If Len(GOV_Values(0)) > 7 Then
            mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "',a.Termination_Date,  " & _
                "'EICH', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'EICH', a.RefF8, a.RefEI, a.RefSY,  " & _
                "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(0) & "',7), right('" & GOV_Values(0) & "',len('" & GOV_Values(0) & "') - 7), 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                "FROM " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers a " & _
                "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and a.NPI = '" & GOVTIN(1) & "' and left('" & GOVTIN(2) & "',10) = left(a.ZP4_Addr1_FA,10) and len('" & GOV_Values(0) & "') > 7 and a.Sub_Type = '11' and a.PPO_Code = 'NonPar' "
'AND left(inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10)
  
                x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If
        'what if its less than 7??
           
            'match on TIN and Addr
            If Len(GOV_Values(0)) <= 7 Then
            mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "',a.Termination_Date,  " & _
                "'EICH', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'EICH', a.RefF8, a.RefEI, a.RefSY,  " & _
                "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(0) & "',7), a.contract2, 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                "FROM " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers a " & _
                "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and a.NPI = '" & GOVTIN(1) & "' and left('" & GOVTIN(2) & "',10) = left(a.ZP4_Addr1_FA,10) and len('" & GOV_Values(0) & "') <= 7 and a.Sub_Type = '11' and a.PPO_Code = 'NonPar' "
'AND left(inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10)
  
                x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If
        End If

        GOVTIN.MoveNext
        Wend
        '20140219 - end if
End Function
Function Pekin_EICH_Lookup_inbound()
'20150714 - this was in the 20150403 program, got removed at some point.  Going back in now.
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset

If npConn.State = adStateOpen Then npConn.Close
Call PKN_POS_Conn_EICH

'check <> 11
    If GOVTIN.State = adStateOpen Then GOVTIN.Close
'select PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.[ASI_PTType]
'Call PKN_POS_Conn

    mainQry = "select distinct [85_SSN_TIN], [NPI] " & _
    "from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers "
          
    GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
 
    While Not GOVTIN.EOF
    If GOV_Values.State = adStateOpen Then GOV_Values.Close

    mainQry = "select top 1 Upper(ECH.dbo.All_Providers.PRV_Contract), ECH.dbo.All_Providers.PRV_eff_date, ECH.dbo.All_Providers.PRV_Addr1 " & _
    "from ECH.dbo.All_Providers " & _
    "where ECH.dbo.All_Providers.[PRV_TIN] = '" & GOVTIN(0) & "' and " & _
    "ECH.dbo.All_Providers.[PRV_NPI] = '" & GOVTIN(1) & "'"
          
    GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic

        If Not GOV_Values.EOF Then

            If Len(GOV_Values(0)) > 7 Then
            mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
                "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, net_pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "',a.Termination_Date,  " & _
                "'EICH', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                "a.Client_code, a.In_file, a.net_pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'EICH', a.RefF8, a.RefEI, a.RefSY,  " & _
                "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(0) & "',7), right('" & GOV_Values(0) & "',len('" & GOV_Values(0) & "') - 7), 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                "FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers a " & _
                "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and a.NPI = '" & GOVTIN(1) & "' and len('" & GOV_Values(0) & "') > 7 and a.Sub_Type <> '11' and a.PPO_Code = 'NonPar' "

                x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If
            
             If Len(GOV_Values(0)) <= 7 Then
                mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
                "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, net_pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "' ,a.Termination_Date,  " & _
                "'EICH', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                "a.Client_code, a.In_file, a.net_pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'EICH', a.RefF8, a.RefEI, a.RefSY,  " & _
                "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(0) & "',7), a.contract2, 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                "FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers a " & _
                "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and a.NPI = '" & GOVTIN(1) & "' and len('" & GOV_Values(0) & "') <= 7 and a.Sub_Type <> '11' and a.PPO_Code = 'NonPar' "

                x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If
          End If

        GOVTIN.MoveNext
        Wend
            
'check = 11

If GOVTIN.State = adStateOpen Then GOVTIN.Close
'select PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.[ASI_PTType]
'Call PKN_POS_Conn

    mainQry = "select distinct [85_SSN_TIN], [NPI], ZP4_Addr1_FA  " & _
    "from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers "
          
    GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
 
    While Not GOVTIN.EOF
    If GOV_Values.State = adStateOpen Then GOV_Values.Close

    mainQry = "select top 1 Upper(ECH.dbo.All_Providers.PRV_Contract), ECH.dbo.All_Providers.PRV_eff_date, ECH.dbo.All_Providers.PRV_Addr1 " & _
    "from ECH.dbo.All_Providers " & _
    "where ECH.dbo.All_Providers.[PRV_TIN] = '" & GOVTIN(0) & "' and " & _
    "ECH.dbo.All_Providers.[PRV_NPI] = '" & GOVTIN(1) & "' and " & _
    "left(ECH.dbo.All_Providers.[PRV_Addr1],10) = left('" & GOVTIN(2) & "',10)"
          
    GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic

        If Not GOV_Values.EOF Then
        

        'Stop
        'match on TIN and Addr
            If Len(GOV_Values(0)) > 7 Then
            mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
                "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, net_pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "',a.Termination_Date,  " & _
                "'EICH', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                "a.Client_code, a.In_file, a.net_pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'EICH', a.RefF8, a.RefEI, a.RefSY,  " & _
                "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(0) & "',7), right('" & GOV_Values(0) & "',len('" & GOV_Values(0) & "') - 7), 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                "FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers a " & _
                "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and a.NPI = '" & GOVTIN(1) & "' and left('" & GOVTIN(2) & "',10) = left(a.ZP4_Addr1_FA,10) and len('" & GOV_Values(0) & "') > 7 and a.Sub_Type = '11' and a.PPO_Code = 'NonPar' "
'AND left(inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10)
  
                x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If
        'what if its less than 7??
           
            'match on TIN and Addr
            If Len(GOV_Values(0)) <= 7 Then
            mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
                "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, net_pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "',a.Termination_Date,  " & _
                "'EICH', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                "a.Client_code, a.In_file, a.net_pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'EICH', a.RefF8, a.RefEI, a.RefSY,  " & _
                "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(0) & "',7), a.contract2, 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                "FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers a " & _
                "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and a.NPI = '" & GOVTIN(1) & "' and left('" & GOVTIN(2) & "',10) = left(a.ZP4_Addr1_FA,10) and len('" & GOV_Values(0) & "') <= 7 and a.Sub_Type = '11' and a.PPO_Code = 'NonPar' "
'AND left(inbound_EDI_Providers.[ZP4_ADDR1_FA], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10)
  
                x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If
        End If

        GOVTIN.MoveNext
        Wend
        '20140219 - end if
End Function

Function PPO_Routing_PSE() '20131218

If STRCLIENT_CODE = "PSE006" Then

If flgPPO_Routing = "Y" Or flgPPO_Routing = "y" Then

Call BOG_lookup

'20180315 - stopping QHS
If STRCLIENT_CODE = "PSE006x" Then
    '20140127-20140228
    Call QHS_lookup
    '20151020 - making this live
    Call QHS_lookup_discounts
    '20151020
    Call QHS_lookup_NPI
    '20140127-20140228 - end
    '20150609 - this is to go into effect 7/1/2015
    '20150629 - added check for HCFA file.  This went live the evening of 6/30
    If Left(Right(GS_8, 5), 3) = "222" Or Left(Right(GS_8, 5), 3) = "098" Then
        mainQry = "update " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
          "set pricing = 'D', dtype = 'C', sched = '', drate = '0.550', " & _
          "contract = '', contract2 = '', contract_style = '', Effective_Date = '20150701', Termination_Date = '' " & _
          "where PPO_Code = 'QHS' and [85_SSN_TIN] = '391127163' " & _
          "and (PRV_Degree = 'NP' or PRV_Degree = 'PA') "
        x = ExecuteSQL2(mainQry, spErr, sqlRow)
    End If
End If
'20180315 - end
'20150609
'20141222 - SEHN
Call SEHN_lookup

'20171227 - eff 1/1/2018 - We have an NPI table, as we have 2 different contracts for PED and ADULT
Call SEHN_lookup_NPI
'20171227 - end
'20141222 - SEHN end

'20230616 - COX
Call COX_lookup

'20130402
'20130124 - if NHP then we'll do this (names)
'20170629 - we may want to do a view since we have duplicate info in the NHP table:
'20150331 - create a view to get the earliest effective

'20170630 - drop the view
shConn.Execute "IF OBJECT_ID('[view_nhp_name_" & STRCLIENT_CODE & "]', 'V') IS NOT NULL DROP VIEW [view_nhp_name_" & STRCLIENT_CODE & "] "

shConn.Execute "CREATE VIEW [dbo].[View_NHP_Name_" & STRCLIENT_CODE & "] AS " & _
            "SELECT max(eff_date) as eff_date, term_date, ppo_code, discount, fee_sched, tin, client_code, last_name, first_name " & _
            "From PPO_Routing.dbo.PPO_by_Tin_NHP " & _
            "GROUP BY eff_date, term_date, ppo_code, discount, fee_sched, tin, client_code, last_name, first_name "
            
'20180411 - need view for making NHP matching
'Stop
'20180412 - actually, we still have our view of secondary, lets comment this out.
'mainQry = "drop VIEW [dbo].[View_secondary_edi_providers_" & STRCLIENT_CODE & "]"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'If spErr Like "*Cannot drop*" Then spErr = ""


'shConn.Execute "CREATE VIEW [dbo].[View_secondary_edi_providers_" & STRCLIENT_CODE & "] AS " & _
'               "select * from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers where bli_key in ( " & _
'               "select min(bli_key) " & _
'               "From " & STRCLIENT_CODE & ".dbo.secondary_edi_providers " & _
'               "group by bli_id) "
'Stop
'20180411 - end

'shConn.Execute "CREATE VIEW [dbo].[Secondary_" & STRCLIENT_CODE & "] AS " & _
            "SELECT max(eff_date) as eff_date, term_date, ppo_code, discount, fee_sched, tin, client_code, last_name, first_name " & _
            "From PPO_Routing.dbo.PPO_by_Tin_NHP " & _
            "GROUP BY eff_date, term_date, ppo_code, discount, fee_sched, tin, client_code, last_name, first_name "
                        
'mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
"[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
"ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
"contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
"select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
"a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
"a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.Spec_Code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, [view_nhp_name_" & STRCLIENT_CODE & "].Eff_Date, " & _
"isnull([view_nhp_name_" & STRCLIENT_CODE & "].Term_Date,'99999999'), [view_nhp_name_" & STRCLIENT_CODE & "].PPO_Code, a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
"a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
"a.Client_code, a.In_file, a.NetPay, [view_nhp_name_" & STRCLIENT_CODE & "].discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
"a.NPI, a.PPO_Plan, a.pricing, a.panel, [view_nhp_name_" & STRCLIENT_CODE & "].fee_sched, a.dtype, [view_nhp_name_" & STRCLIENT_CODE & "].discount, '', '', '', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
"a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.REF_D9 " & _
"From " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers a join [view_nhp_name_" & STRCLIENT_CODE & "] on a.[85_SSN_TIN] = [view_nhp_name_" & STRCLIENT_CODE & "].TIN " & _
"AND a.[82_lAST_ORG] = [view_nhp_name_" & STRCLIENT_CODE & "].LAST_NAME AND a.[82_FIRST] = [view_nhp_name_" & STRCLIENT_CODE & "].FIRST_NAME and len(ltrim(rtrim(a.[82_FIRST]))) > '0'" & _
"where [view_nhp_name_" & STRCLIENT_CODE & "].ppo_code = 'NHP'"

'20180411 - going to go off our view of secondary
mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
"[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
"ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
"contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
"select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
"a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
"a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.Spec_Code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, [view_nhp_name_" & STRCLIENT_CODE & "].Eff_Date, " & _
"isnull([view_nhp_name_" & STRCLIENT_CODE & "].Term_Date,'99999999'), [view_nhp_name_" & STRCLIENT_CODE & "].PPO_Code, a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
"a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
"a.Client_code, a.In_file, a.NetPay, [view_nhp_name_" & STRCLIENT_CODE & "].discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
"a.NPI, a.PPO_Plan, a.pricing, a.panel, [view_nhp_name_" & STRCLIENT_CODE & "].fee_sched, a.dtype, [view_nhp_name_" & STRCLIENT_CODE & "].discount, '', '', '', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
"a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.REF_D9 " & _
"From [View_secondary_edi_providers_" & STRCLIENT_CODE & "] a join [view_nhp_name_" & STRCLIENT_CODE & "] on a.[85_SSN_TIN] = [view_nhp_name_" & STRCLIENT_CODE & "].TIN " & _
"AND a.[82_lAST_ORG] = [view_nhp_name_" & STRCLIENT_CODE & "].LAST_NAME AND a.[82_FIRST] = [view_nhp_name_" & STRCLIENT_CODE & "].FIRST_NAME and len(ltrim(rtrim(a.[82_FIRST]))) > '0'" & _
"where [view_nhp_name_" & STRCLIENT_CODE & "].ppo_code = 'NHP'"

'mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
"[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
"ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
"contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
"select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
"a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
"a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.Spec_Code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, PPO_Routing.dbo.PPO_by_Tin_NHP.Eff_Date, " & _
"isnull(PPO_Routing.dbo.PPO_by_Tin_NHP.Term_Date,'99999999'), PPO_Routing.dbo.PPO_by_Tin_NHP.PPO_Code, a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
"a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
"a.Client_code, a.In_file, a.NetPay, PPO_Routing.dbo.PPO_by_Tin_NHP.discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
"a.NPI, a.PPO_Plan, a.pricing, a.panel, PPO_Routing.dbo.PPO_by_Tin_NHP.fee_sched, a.dtype, PPO_Routing.dbo.PPO_by_Tin_NHP.discount, '', '', '', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
"a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.REF_D9 " & _
"From " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers a join PPO_Routing.dbo.PPO_by_Tin_NHP on a.[85_SSN_TIN] = PPO_Routing.dbo.PPO_by_Tin_NHP.TIN " & _
"AND a.[82_lAST_ORG] = PPO_Routing.dbo.PPO_by_Tin_NHP.LAST_NAME AND a.[82_FIRST] = PPO_Routing.dbo.PPO_by_Tin_NHP.FIRST_NAME and len(ltrim(rtrim(a.[82_FIRST]))) > '0'" & _
"where ppo_routing.dbo.ppo_by_tin_NHP.ppo_code = 'NHP'"


'20130313 - REMOVED THIS:
'Secondary_EDI_Providers.[85_lAST_ORG] = PPO_Routing.dbo.PPO_by_Tin_NHP.Office_Name
'20130124 - we do this where we are not NHP, we'll have a seperate query for them.
'20130129 - added "AND Left(Secondary_EDI_Providers.[85_lAST_ORG], 10) = left(PPO_Routing.dbo.PPO_by_Tin.Office_Name, 10)"
'    "From inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND Left(inbound_EDI_Providers.[82_lAST_ORG],5) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_LAST_NAME, 5) AND left(inbound_EDI_Providers.[82_FIRST], 1) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME, 1) AND left(inbound_EDI_Providers.[ZP4_ADDR1], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) and len(inbound_EDI_Providers.[82_FIRST]) > '0' " & _
    "SET IDENTITY_INSERT Inbound_EDI_Providers OFF"
'20130204 - was this:
'"AND Left(Secondary_EDI_Providers.[85_lAST_ORG], 10) = left(PPO_Routing.dbo.PPO_by_Tin.Office_Name, 10) AND Left(Secondary_EDI_Providers.[82_lAST_ORG],5) = left(PPO_Routing.dbo.PPO_by_Tin.LAST_NAME, 5) AND left(Secondary_EDI_Providers.[82_FIRST], 1) = left(PPO_Routing.dbo.PPO_by_Tin.FIRST_NAME, 1) and len(ltrim(rtrim(Secondary_EDI_Providers.[82_FIRST]))) > '0'" & _

x = ExecuteSQL2(mainQry, spErr, sqlRow)

If spErr Like "*Duplicate key was ignored." Then
    spErr = ""
End If

'20170630 - drop that view
'shConn.Execute "DROP VIEW [dbo].[view_nhp_name_" & STRCLIENT_CODE & "]"
'20170630 - drop the view
shConn.Execute "IF OBJECT_ID('[view_nhp_name_" & STRCLIENT_CODE & "]', 'V') IS NOT NULL DROP VIEW [view_nhp_name_" & STRCLIENT_CODE & "] "

shConn.Execute "CREATE VIEW [dbo].[View_NHP_Name_" & STRCLIENT_CODE & "] AS " & _
            "SELECT max(eff_date) as eff_date, term_date, ppo_code, discount, fee_sched, tin, client_code, last_name, first_name, office_name " & _
            "From PPO_Routing.dbo.PPO_by_Tin_NHP " & _
            "GROUP BY eff_date, term_date, ppo_code, discount, fee_sched, tin, client_code, last_name, first_name, office_name "
'nhp - office (no name)

'20180411 - we need the view of Secondary for NHP here as well
'Stop
'20180411 - end NHP view matching

'mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
"[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
"ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
"contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
"select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
"a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
"a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.Spec_Code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, [view_nhp_name_" & STRCLIENT_CODE & "].Eff_Date, " & _
"isnull([view_nhp_name_" & STRCLIENT_CODE & "].Term_Date,'99999999'), [view_nhp_name_" & STRCLIENT_CODE & "].PPO_Code, a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
"a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
"a.Client_code, a.In_file, a.NetPay, [view_nhp_name_" & STRCLIENT_CODE & "].discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
"a.NPI, a.PPO_Plan, a.pricing, a.panel, [view_nhp_name_" & STRCLIENT_CODE & "].fee_sched, a.dtype, [view_nhp_name_" & STRCLIENT_CODE & "].discount, '', '', '', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
"a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.REF_D9 " & _
"From " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers a join [view_nhp_name_" & STRCLIENT_CODE & "] on a.[85_SSN_TIN] = [view_nhp_name_" & STRCLIENT_CODE & "].TIN " & _
"AND a.[85_lAST_ORG] = [view_nhp_name_" & STRCLIENT_CODE & "].Office_Name and len(ltrim(rtrim(a.[82_FIRST]))) = '0'" & _
"where [view_nhp_name_" & STRCLIENT_CODE & "].ppo_code = 'NHP' and [view_nhp_name_" & STRCLIENT_CODE & "].first_name is null "


'20180411 - using our view of secondary
mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
"[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
"ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
"contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
"select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
"a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
"a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.Spec_Code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, [view_nhp_name_" & STRCLIENT_CODE & "].Eff_Date, " & _
"isnull([view_nhp_name_" & STRCLIENT_CODE & "].Term_Date,'99999999'), [view_nhp_name_" & STRCLIENT_CODE & "].PPO_Code, a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
"a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
"a.Client_code, a.In_file, a.NetPay, [view_nhp_name_" & STRCLIENT_CODE & "].discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
"a.NPI, a.PPO_Plan, a.pricing, a.panel, [view_nhp_name_" & STRCLIENT_CODE & "].fee_sched, a.dtype, [view_nhp_name_" & STRCLIENT_CODE & "].discount, '', '', '', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
"a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.REF_D9 " & _
"From [View_secondary_edi_providers_" & STRCLIENT_CODE & "] a join [view_nhp_name_" & STRCLIENT_CODE & "] on a.[85_SSN_TIN] = [view_nhp_name_" & STRCLIENT_CODE & "].TIN " & _
"AND a.[85_lAST_ORG] = [view_nhp_name_" & STRCLIENT_CODE & "].Office_Name and len(ltrim(rtrim(a.[82_FIRST]))) = '0'" & _
"where [view_nhp_name_" & STRCLIENT_CODE & "].ppo_code = 'NHP' and [view_nhp_name_" & STRCLIENT_CODE & "].first_name is null "

'mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
"[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
"ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
"contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
"select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
"a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
"a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.Spec_Code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, PPO_Routing.dbo.PPO_by_Tin_NHP.Eff_Date, " & _
"isnull(PPO_Routing.dbo.PPO_by_Tin_NHP.Term_Date,'99999999'), PPO_Routing.dbo.PPO_by_Tin_NHP.PPO_Code, a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
"a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
"a.Client_code, a.In_file, a.NetPay, PPO_Routing.dbo.PPO_by_Tin_NHP.discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
"a.NPI, a.PPO_Plan, a.pricing, a.panel, PPO_Routing.dbo.PPO_by_Tin_NHP.fee_sched, a.dtype, PPO_Routing.dbo.PPO_by_Tin_NHP.discount, '', '', '', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
"a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.REF_D9 " & _
"From " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers a join PPO_Routing.dbo.PPO_by_Tin_NHP on a.[85_SSN_TIN] = PPO_Routing.dbo.PPO_by_Tin_NHP.TIN " & _
"AND a.[85_lAST_ORG] = PPO_Routing.dbo.PPO_by_Tin_NHP.Office_Name and len(ltrim(rtrim(a.[82_FIRST]))) = '0'" & _
"where ppo_routing.dbo.ppo_by_tin_NHP.ppo_code = 'NHP' and ppo_routing.dbo.ppo_by_tin_NHP.first_name is null "
'20130125 - djs - fix the above statement, at the end saying where first_name is null in our matching table.
'20130124 - we do this where we are not NHP, we'll have a seperate query for them.
'    "From inbound_EDI_Providers join ACS158.dbo." & flgPPO_Routing & " on inbound_EDI_Providers.[85_SSN_TIN] = ACS158.dbo." & flgPPO_Routing & ".PRV_TIN AND Left(inbound_EDI_Providers.[82_lAST_ORG],5) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_LAST_NAME, 5) AND left(inbound_EDI_Providers.[82_FIRST], 1) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME, 1) AND left(inbound_EDI_Providers.[ZP4_ADDR1], 10) = left(ACS158.dbo." & flgPPO_Routing & ".PRV_ADDR1,10) and len(inbound_EDI_Providers.[82_FIRST]) > '0' " & _
    "SET IDENTITY_INSERT Inbound_EDI_Providers OFF"

'20130204 - was this:
'"AND Left(Secondary_EDI_Providers.[85_lAST_ORG], 10) = left(PPO_Routing.dbo.PPO_by_Tin.Office_Name, 10) and len(ltrim(rtrim(Secondary_EDI_Providers.[82_FIRST]))) = '0'" & _

x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130124 - end NHP

If spErr Like "*Duplicate key was ignored." Then
    spErr = ""
End If

'20170630 - drop that view
'shConn.Execute "DROP VIEW [dbo].[view_nhp_name_" & STRCLIENT_CODE & "]"
'20170630 - drop the view
shConn.Execute "IF OBJECT_ID('[view_nhp_name_" & STRCLIENT_CODE & "]', 'V') IS NOT NULL DROP VIEW [view_nhp_name_" & STRCLIENT_CODE & "] "

'20140117 - made this client specific in the where
'mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
"[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
"ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
"contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
"select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
"a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
"a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.Spec_Code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, PPO_Routing.dbo.PPO_by_Tin.Eff_Date, " & _
"isnull(PPO_Routing.dbo.PPO_by_Tin.Term_Date,'99999999'), PPO_Routing.dbo.PPO_by_Tin.PPO_Code, a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
"a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
"a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
"a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, '', '', '', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
"a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.REF_D9 " & _
"From " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers a join PPO_Routing.dbo.PPO_by_Tin on a.[85_SSN_TIN] = PPO_Routing.dbo.PPO_by_Tin.TIN where ppo_routing.dbo.ppo_by_tin.ppo_code <> 'NHP' and a.ppo_code <> 'NHP' and PPO_Routing.dbo.PPO_by_Tin.Client_Code = '" & STRCLIENT_CODE & "' "

'20150331 - create a view to get the earliest effective
'20180413 - we have a different view to get the records, it will be the distinct entries:
shConn.Execute "create view [dbo].[View_PPO_by_TIN_" & STRCLIENT_CODE & "] AS " & _
            "SELECT ppo_code, MAX(eff_date) AS eff_date, term_date, TIN, client_code " & _
            "From PPO_Routing.dbo.PPO_by_TIN " & _
            "GROUP BY ppo_code, Term_Date, TIN, client_code "

'shConn.Execute "CREATE VIEW [dbo].[View_PPO_by_TIN_" & STRCLIENT_CODE & "] AS " & _
            "SELECT max(eff_date) as eff_date, term_date, ppo_code, tin, client_code " & _
            "From PPO_Routing.dbo.PPO_by_Tin " & _
            "GROUP BY eff_date, term_date, ppo_code, tin, client_code "
            
'20180301/20180410
'20180412 - lets not drop it
'mainQry = "drop VIEW [dbo].[View_secondary_edi_providers_" & STRCLIENT_CODE & "]"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'If spErr Like "*Cannot drop*" Then spErr = ""


'20180410
'shConn.Execute "CREATE VIEW [dbo].[View_secondary_edi_providers_" & STRCLIENT_CODE & "] AS " & _
               "select * from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers where bli_key in ( " & _
               "select min(bli_key) " & _
               "From " & STRCLIENT_CODE & ".dbo.secondary_edi_providers " & _
               "group by bli_id) "

'20180410 - commenting this out
'20140323 - the above was copying down discount and fees when we shouldnt have.  Fixed below.
'mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
"[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
"ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
"contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
"select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
"a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
"a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.Spec_Code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, [dbo].[View_PPO_by_TIN_" & STRCLIENT_CODE & "].Eff_Date, " & _
"isnull([dbo].[View_PPO_by_TIN_" & STRCLIENT_CODE & "].Term_Date,'99999999'), [dbo].[View_PPO_by_TIN_" & STRCLIENT_CODE & "].PPO_Code, a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
"a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
"a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
"a.NPI, a.PPO_Plan, 'X', '', '', 'N', '0.000', '', '', '', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
"a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.REF_D9 " & _
"From " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers a join [dbo].[View_PPO_by_TIN_" & STRCLIENT_CODE & "] on a.[85_SSN_TIN] = [dbo].[View_PPO_by_TIN_" & STRCLIENT_CODE & "].TIN where [dbo].[View_PPO_by_TIN_" & STRCLIENT_CODE & "].ppo_code <> 'NHP' and a.ppo_code <> 'NHP' and [dbo].[View_PPO_by_TIN_" & STRCLIENT_CODE & "].Client_Code = '" & STRCLIENT_CODE & "' "

'20180410 - new
mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
"[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
"ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
"contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
"select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
"a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
"a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.Spec_Code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, [dbo].[View_PPO_by_TIN_" & STRCLIENT_CODE & "].Eff_Date, " & _
"isnull([dbo].[View_PPO_by_TIN_" & STRCLIENT_CODE & "].Term_Date,'99999999'), [dbo].[View_PPO_by_TIN_" & STRCLIENT_CODE & "].PPO_Code, a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
"a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
"a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
"a.NPI, a.PPO_Plan, 'X', '', '', 'N', '0.000', '', '', '', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
"a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.REF_D9 " & _
"From [View_secondary_edi_providers_" & STRCLIENT_CODE & "] a join [dbo].[View_PPO_by_TIN_" & STRCLIENT_CODE & "] on a.[85_SSN_TIN] = [dbo].[View_PPO_by_TIN_" & STRCLIENT_CODE & "].TIN where [dbo].[View_PPO_by_TIN_" & STRCLIENT_CODE & "].ppo_code <> 'NHP' and a.ppo_code <> 'NHP' and [dbo].[View_PPO_by_TIN_" & STRCLIENT_CODE & "].Client_Code = '" & STRCLIENT_CODE & "' "


'20140323 - the above was copying down discount and fees when we shouldnt have.  Fixed below.
'mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
"[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
"ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
"contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
"select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
"a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
"a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.Spec_Code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, PPO_Routing.dbo.PPO_by_Tin.Eff_Date, " & _
"isnull(PPO_Routing.dbo.PPO_by_Tin.Term_Date,'99999999'), PPO_Routing.dbo.PPO_by_Tin.PPO_Code, a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
"a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
"a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
"a.NPI, a.PPO_Plan, 'X', '', '', 'N', '0.000', '', '', '', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
"a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.REF_D9 " & _
"From " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers a join PPO_Routing.dbo.PPO_by_Tin on a.[85_SSN_TIN] = PPO_Routing.dbo.PPO_by_Tin.TIN where ppo_routing.dbo.ppo_by_tin.ppo_code <> 'NHP' and a.ppo_code <> 'NHP' and PPO_Routing.dbo.PPO_by_Tin.Client_Code = '" & STRCLIENT_CODE & "' "


'20130124 - we do this where we are not NHP, we'll have a seperate query for them.
x = ExecuteSQL2(mainQry, spErr, sqlRow)

If spErr Like "*Duplicate key was ignored." Then
    spErr = ""
End If
'20150331
'20150330 - drop that view
shConn.Execute "DROP VIEW [dbo].[View_PPO_by_TIN_" & STRCLIENT_CODE & "]"

'20180410 - 20180301
'20180412 - lets not drop it
'mainQry = "drop VIEW [dbo].[View_secondary_edi_providers_" & STRCLIENT_CODE & "]"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'If spErr Like "*Cannot drop*" Then spErr = ""

'20140117 - made the client match in where.
'20130402 - NEW - we need to update the eff/term with the tin/ppo info we just populated into secondary

'20170703 - we are getting the effective date above in the query, no need to do it like this.
'commenting out
'mainQry = "Update " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers Set Effective_Date =  PPO_Routing.dbo.PPO_by_Tin.Eff_Date, Termination_Date = isnull(PPO_Routing.dbo.PPO_by_Tin.Term_Date,'99999999') " & _
'"From " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers join PPO_Routing.dbo.PPO_by_Tin on " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.[85_SSN_TIN] = PPO_Routing.dbo.PPO_by_Tin.TIN and " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.ppo_code = ppo_routing.dbo.ppo_by_tin.ppo_code and PPO_Routing.dbo.PPO_by_Tin.Client_Code = '" & STRCLIENT_CODE & "' "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)

'end 20130402


mainQry = "Update " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers Set Termination_Date = '' where Termination_Date = '9'"
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20140117 - made the client match in where
mainQry = "delete from " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers from " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers join PPO_Routing.dbo.PPO_by_Tin on " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.[85_SSN_TIN] = PPO_Routing.dbo.PPO_by_Tin.TIN and " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers.PPO_Code = 'NonPar' and PPO_Routing.dbo.PPO_by_Tin.Client_Code = '" & STRCLIENT_CODE & "'"
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20140117 - made the client match in where
mainQry = "delete from " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers from " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers join PPO_Routing.dbo.PPO_by_Tin on " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.[85_SSN_TIN] = PPO_Routing.dbo.PPO_by_Tin.TIN and " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers.PPO_Code = '' and PPO_Routing.dbo.PPO_by_Tin.Client_Code = '" & STRCLIENT_CODE & "'"
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20140117 - made the client match in where
'20130129 - need to do fee_sched cross-referencing for the recs we just added for NHP
mainQry = "update " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers set " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.sched = PPO_Routing.dbo.PPO_Fee_Xref_Table.outbound_fee_name from " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers join PPO_Routing.dbo.PPO_Fee_Xref_Table on " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.sched = PPO_Routing.dbo.PPO_Fee_Xref_Table.inbound_fee_name and " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers.PPO_Code = PPO_Routing.dbo.PPO_Fee_Xref_Table.Fee_PPO_Code and PPO_Routing.dbo.PPO_Fee_Xref_Table.Client_Code = '" & STRCLIENT_CODE & "' "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'end 20130129
End If
'end DJS - 20100122
'***********************************************************

'20100421 - HPS and HPSA - djs
'needs to go where it belongs though...
'mainQry = "Update Secondary_EDI_Providers Set Effective_Date = PPO_Routing.dbo.PPO_by_TIN.Eff_Date " & _
'          "FROM Secondary_EDI_Providers INNER JOIN PPO_Routing.dbo.PPO_by_TIN ON Secondary_EDI_Providers.PPO_Code = PPO_Routing.dbo.PPO_by_TIN.PPO_Code AND " & _
'          "Secondary_EDI_Providers.[85_SSN_TIN] = PPO_Routing.dbo.PPO_by_TIN.TIN WHERE (Secondary_EDI_Providers_1.PPO_Code in ('HPS','HPSA'))"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'end 20100421

'***** 20080519 - DJS **************************************
'***** PPI Logic *** PPI and INP get copied as IHG *********
mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
"[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
"ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
"contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
"select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
"a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
"a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.Spec_Code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, a.Effective_Date, " & _
"a.Termination_Date, 'IHG', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
"a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
"a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
"a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
"a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.REF_D9 " & _
"From " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers a Where a.PPO_code in('PPI','INP')"
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'***** end PPI Logic ***************************************

'- 20100204 - we don't want to do this for if we are hitting PPO_by_Tin table, so....
If flgPPO_Routing = "Y" Or flgPPO_Routing = "y" Then
Else
'***** 20090612 - DJS **************************************
'***** EOS / EOP Logic *** EOS get copied as EOP where the county is NOT SHEBOYGAN *********
'***** note:  I left the "in (" statements in there incase Sue says to add more counties or PPOs ****
mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
"[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
"ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
"contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
"select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
"a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
"a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.Spec_Code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, a.Effective_Date, " & _
"a.Termination_Date, 'EOP', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
"a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
"a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
"a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
"a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.REF_D9 " & _
"From " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers a join ppo_xref ON a.PPO_Code = ppo_xref.Inbound_PPo_code And a.Client_code = ppo_xref.Client_Code Where ppo_xref.outbound_PPO_Code = 'EOS' and ZP4_County not in ('Sheboygan')"

x = ExecuteSQL2(mainQry, spErr, sqlRow)



End If
'end 20100204

'***** end EOS / EOP Logic ***************************************

        'If Len(spErr) > 0 Then GoTo SP_SQL_Error
        mainQry = "Select Count(BLI_key) As Total FROM " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers"
        x = ExecuteSQL(mainQry, rscol, rsmodal)
        cntSecondary1 = Trim(rscol(0, 0))
        x = Step_Complete(6, cntSecondary1 & " records moved to Secondary")
        x = UpdateReporter("secondary='" & Trim(rscol(0, 0)) & "'")
        DoEvents

'***************2007*****************************

'******** added for PSE006 *************
If flgIRoute = "Y" Then
    mainQry = "DELETE FROM " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers " & _
        "WHERE rtrim(ltrim(bli_id)) + rtrim(ltrim(isnull(ppo_code,space(0)))) " & _
        "+ rtrim(ltrim(isnull(effective_date,space(0)))) " & _
        "+ rtrim(ltrim(isnull(termination_date,space(0))))IN" & _
        "(SELECT rtrim(ltrim(bli_id)) + rtrim(ltrim(isnull(ppo_code,space(0)))) " & _
        "+ rtrim(ltrim(isnull(effective_date,space(0)))) " & _
        "+ rtrim(ltrim(isnull(termination_date,space(0))))" & _
        "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers WHERE lookup_result LIKE '%exact%' AND " & _
        "(release_flag is null OR release_flag<>'Not_Released'))"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    'If Len(spErr) > 0 Then GoTo SP_SQL_Error
' Set inbound ppo code back to original
    mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET PPO_Code = Original_PPO"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    'If Len(spErr) > 0 Then GoTo SP_SQL_Error
' De-dupe Temp_Secondary
    mainQry = "DELETE FROM " & STRCLIENT_CODE & ".dbo.Temp_Secondary WHERE temp_key NOT IN(" & _
        "Select min(temp_key) From " & STRCLIENT_CODE & ".dbo.Temp_Secondary Group By bli,ppo)"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
   ' If Len(spErr) > 0 Then GoTo SP_SQL_Error
' Update repricing info in Secondary_EDI_Providers in case it was duped out
    mainQry = "UPDATE s SET s.ppo_code=t.ppo, s.spec_code=t.spec, s.effective_date=eff, s.termination_date=trm, s.pricing=t.pricing, " & _
        "s.panel=t.panel, s.sched=t.sched, s.dtype=t.dtype, s.drate=t.drate, s.contract=t.contract, s.contract2=t.contract2, s.contract_style=t.contract_style, " & _
        "s.lookup_result=t.lookup, s.release_flag=t.release FROM " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers s JOIN " & STRCLIENT_CODE & ".dbo.Temp_Secondary t ON " & _
        "rtrim(ltrim(s.bli_id)) + rtrim(ltrim(isnull(s.ppo_code,space(0))))=" & _
        "rtrim(ltrim(t.bli)) + rtrim(ltrim(isnull(t.ppo,space(0))))"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    'If Len(spErr) > 0 Then GoTo SP_SQL_Error
    mainQry = "UPDATE c SET c.new_ppo=s.ppo_code, c.spec_code=s.spec_code, c.effective_date=s.effective_date, c.termination_date=s.termination_date, c.pricing=s.pricing, " & _
        "c.panel=s.panel, c.dtype=s.dtype, c.drate=s.drate, c.contract=s.contract, c.contract2=s.contract2, c.contract_style=s.contract_style " & _
        "FROM " & STRCLIENT_CODE & ".dbo.chekka c JOIN " & STRCLIENT_CODE & ".dbo.secondary_edi_providers s ON " & _
        "c.bli_key=s.bli_key"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If
End If
End Function

Function BOG_lookup()
'20131231

Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update " & STRCLIENT_CODE & ".dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

If UCase(STRCLIENT_CODE) = "PSE006" Then
'20130815 - Tin, last, first, Addr
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call PSEBOG_Conn

'20180410 - commented out
'If GOVTIN.State = adStateOpen Then GOVTIN.Close
'mainQry = "select distinct [85_SSN_TIN] " & _
          "from " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers "
'GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
''GOVTIN gives us the NPI number of the data in inbound

'20180301
mainQry = "drop VIEW [dbo].[View_secondary_edi_providers_" & STRCLIENT_CODE & "]"
x = ExecuteSQL2(mainQry, spErr, sqlRow)
If spErr Like "*Cannot drop*" Then spErr = ""


shConn.Execute "CREATE VIEW [dbo].[View_secondary_edi_providers_" & STRCLIENT_CODE & "] AS " & _
               "select * from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers where FA_Country <> 'Added' and bli_key in ( " & _
               "select min(bli_key) " & _
               "From " & STRCLIENT_CODE & ".dbo.secondary_edi_providers where Upper(FA_Country) <> 'ADDED' " & _
               "group by bli_id) "

'20180301

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN] " & _
          "from [View_secondary_edi_providers_" & STRCLIENT_CODE & "] "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
'20130906 - we want spec, eff, term.
'mainQry = "select top 1 CAP165.dbo.All_Providers.[prv_spec1] " & _

mainQry = "select top 1 BOG.dbo.All_Providers.[prv_eff_date], BOG.dbo.All_Providers.[prv_trm_date], BOG.dbo.All_Providers.[PRV_Discount_Rate] " & _
          "from BOG.dbo.All_Providers " & _
          "where BOG.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers set " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers.[spec_code] = CAP165.dbo.All_Providers.[prv_spec1] " & _

'20180410 - comment out
'20130906
'mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(0) & "', '" & GOV_Values(1) & "',  " & _
    "'BOG', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, 'D', '" & GOV_Values(2) & "', a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers a " & _
    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' "
    
'20180410 - 20180301 reading from the view
mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(0) & "', '" & GOV_Values(1) & "',  " & _
    "'BOG', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, 'D', '" & GOV_Values(2) & "', a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
    "FROM [View_secondary_edi_providers_" & STRCLIENT_CODE & "] a " & _
    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    

    mainQry = "update " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers set " & _
          "FA_Country = 'MATCHED' " & _
          "where " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "'  "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130906 - end

'mainQry = "update " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers set " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers.[spec_code] = '" & GOV_Values(0) & "' " & _
"where secondary_EDI_Providers.[85_SSN_TIN] = CAP165.dbo.All_Providers.PRV_TIN AND " & _
"Left(secondary_EDI_Providers.[82_lAST_ORG],5) = left(CAP165.dbo.All_Providers.PRV_LAST_NAME, 5) AND " & _
"left(secondary_EDI_Providers.[82_FIRST], 1) = left(CAP165.dbo.All_Providers.PRV_FIRST_NAME, 1) AND " & _
"left(secondary_EDI_Providers.[ZP4_Addr1], 10) = left(CAP165.dbo.All_Providers.PRV_Addr1, 10) AND " & _
"(" & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers.[spec_code] is null) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If

GOVTIN.MoveNext
Wend

'we are covering this above, not looking at names/office anymore.
''20131223 - now just the offices
'
'If npConn.State = adStateOpen Then npConn.Close
''Call GOVNPI_Conn
'Call PSEBOG_Conn
'
'If GOVTIN.State = adStateOpen Then GOVTIN.Close
'mainQry = "select distinct [85_SSN_TIN], " & _
'          "secondary_EDI_Providers.[85_lAST_ORG] " & _
'          "from " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
'          "where ltrim(rtrim(len([82_first]))) = 0 "
'GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
''GOVTIN gives us the NPI number of the data in inbound
'
'While Not GOVTIN.EOF
'If GOV_Values.State = adStateOpen Then GOV_Values.Close
''20130320 - we only want the left 15 chars
''20130906 - we want spec, eff, term.
''mainQry = "select top 1 CAP165.dbo.All_Providers.[prv_spec1] " & _

'mainQry = "select top 1 BOG.dbo.All_Providers.[prv_eff_date], BOG.dbo.All_Providers.[prv_trm_date], BOG.dbo.All_Providers.[PRV_Discount_Rate] " & _
'          "from BOG.dbo.All_Providers " & _
'          "where BOG.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
'          "BOG.dbo.All_Providers.[prv_fac/off_name] = '" & GOVTIN(1) & "' and " & _
'          "BOG.dbo.All_Providers.[prv_first_name] is null "
'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
''          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
''GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
''GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
'If Not GOV_Values.EOF Then
'
''mainQry = "update " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers set " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers.[spec_code] = CAP165.dbo.All_Providers.[prv_spec1] " & _

''20130906
'mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
'    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
'    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
'    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
'    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
'    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
'    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
'    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(0) & "', '" & GOV_Values(1) & "',  " & _
'    "'BOG', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
'    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
'    "a.Client_code, a.In_file, a.NetPay, a.discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
'    "a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, 'D', '" & GOV_Values(2) & "', a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
'    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
'    "FROM " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers a " & _
'    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
'    "a.[85_lAST_ORG] = '" & GOVTIN(1) & "' and " & _
'    "len(ltrim(rtrim(a.[82_FIRST]))) = 0 "
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'
'    mainQry = "update " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers set " & _
'          "FA_Country = 'MATCHED' " & _
'          "where " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
'          " " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers.[85_lAST_ORG] = '" & GOVTIN(1) & "' AND " & _
'          " ltrim(rtrim(len(" & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers.[82_FIRST]))) = 0 "
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
''20130906 - end
'
''mainQry = "update " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers set " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers.[spec_code] = '" & GOV_Values(0) & "' " & _
'"where secondary_EDI_Providers.[85_SSN_TIN] = CAP165.dbo.All_Providers.PRV_TIN AND " & _
'"Left(secondary_EDI_Providers.[82_lAST_ORG],5) = left(CAP165.dbo.All_Providers.PRV_LAST_NAME, 5) AND " & _
'"left(secondary_EDI_Providers.[82_FIRST], 1) = left(CAP165.dbo.All_Providers.PRV_FIRST_NAME, 1) AND " & _
'"left(secondary_EDI_Providers.[ZP4_Addr1], 10) = left(CAP165.dbo.All_Providers.PRV_Addr1, 10) AND " & _
'"(" & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers.[spec_code] is null) "
''x = ExecuteSQL2(mainQry, spErr, sqlRow)
'
'End If
'
'GOVTIN.MoveNext
'Wend

'20131230 - duplicate BOG as BHS where tin = 391028081
mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers (Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
"[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
"ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
"contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
"select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
"a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
"a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.Spec_Code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '20120901', " & _
"a.Termination_Date, 'BHS', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
"a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
"a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
"a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, 'N', '0.00', a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
"a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.REF_D9 " & _
"From " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers a Where a.PPO_Code = 'BOG' and a.[85_ssn_tin] in ('391028081','391569615','391420944','391341282') "
'20140124 - added last 3 numbers to follow this rule.

x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20131230 - end

'20150109 - sue agrees to remove this query.
'20140404 - Sue says that she has a TIN that is coming in from JMS(??) that is TAL,
'but we should instead send it as BHS with a 4/1/2014 effective date
'mainQry = "update " & STRCLIENT_CODE & ".dbo.secondary_edi_providers " & _
          "set PPO_Code = 'BHS', Effective_Date = '20140401', termination_date = '' " & _
          " " & _
          "where PPO_Code = 'TAL' and [85_ssn_tin] = '391028081' "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20140404 - end

'20180410 - 20180301
'20180412 - lets not drop the view
'mainQry = "drop VIEW [dbo].[View_secondary_edi_providers_" & STRCLIENT_CODE & "]"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'If spErr Like "*Cannot drop*" Then spErr = ""

End If

End Function

Function QHS_lookup()
'20150608 - per sue, I need to implement Contract or Discount table ability.
'20131231
'20140530 - added in to get the effective date from QHS_TIN
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

If UCase(STRCLIENT_CODE) = "PSE006" Then

    '20140219 - differentiate between HCFA and UBs
    'do the UB check
    If Left(Right(GS_8, 5), 3) = "223" Or Left(Right(GS_8, 5), 3) = "096" Then

    If npConn.State = adStateOpen Then npConn.Close

    If GOVTIN.State = adStateOpen Then GOVTIN.Close

    mainQry = "select distinct [85_SSN_TIN] " & _
    "from " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers "

    GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic

    While Not GOVTIN.EOF
    If GOV_Values.State = adStateOpen Then GOV_Values.Close

    mainQry = "select top 1 ExternalDBs.dbo.QHS_Tin.TIN, Upper(ExternalDBs.dbo.QHS_Tin.Contract), ExternalDBs.dbo.QHS_Tin.Effective_Date " & _
    "from ExternalDBs.dbo.QHS_Tin " & _
    "where ExternalDBs.dbo.QHS_Tin.[TIN] = '" & GOVTIN(0) & "' " & _
    "and ExternalDBs.dbo.QHS_Tin.UB_HCFA = 'UB' "

    GOV_Values.Open mainQry, shConn, adOpenStatic, adLockOptimistic

        If Not GOV_Values.EOF Then

            If Len(GOV_Values(1)) > 7 Then
            mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(2) & "',a.Termination_Date,  " & _
                "'QHS', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'QHS', a.RefF8, a.RefEI, a.RefSY,  " & _
                "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(1) & "',7), right('" & GOV_Values(1) & "',len('" & GOV_Values(1) & "') - 7), 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                "FROM " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers a " & _
                "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and len('" & GOV_Values(1) & "') > 7"

                x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If
        'Stop
        'what if its less than 7??
            If Len(GOV_Values(1)) <= 7 Then
                mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(2) & "',a.Termination_Date,  " & _
                "'QHS', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'QHS', a.RefF8, a.RefEI, a.RefSY,  " & _
                "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(1) & "',7), a.contract2, 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                "FROM " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers a " & _
                "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and len('" & GOV_Values(1) & "') <= 7"

                x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If
        End If

        GOVTIN.MoveNext
        Wend
        '20140219 - end if
    End If

    '20140219 - differentiate between HCFA and UBs
    'do the HCFA check
    If Left(Right(GS_8, 5), 3) = "222" Or Left(Right(GS_8, 5), 3) = "098" Then

        If npConn.State = adStateOpen Then npConn.Close

        If GOVTIN.State = adStateOpen Then GOVTIN.Close

        mainQry = "select distinct [85_SSN_TIN] " & _
        "from " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers "

        GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic

        While Not GOVTIN.EOF
        If GOV_Values.State = adStateOpen Then GOV_Values.Close

        mainQry = "select top 1 ExternalDBs.dbo.QHS_Tin.TIN, Upper(ExternalDBs.dbo.QHS_Tin.Contract), ExternalDBs.dbo.QHS_Tin.Effective_Date " & _
        "from ExternalDBs.dbo.QHS_Tin " & _
        "where ExternalDBs.dbo.QHS_Tin.[TIN] = '" & GOVTIN(0) & "' " & _
        "and ExternalDBs.dbo.QHS_Tin.UB_HCFA = 'HCFA' "

        GOV_Values.Open mainQry, shConn, adOpenStatic, adLockOptimistic

            If Not GOV_Values.EOF Then

                If Len(GOV_Values(1)) > 7 Then
                    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(2) & "',a.Termination_Date,  " & _
                    "'QHS', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'QHS', a.RefF8, a.RefEI, a.RefSY,  " & _
                    "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(1) & "',7), right('" & GOV_Values(1) & "',len('" & GOV_Values(1) & "') - 7), 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                    "FROM " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers a " & _
                    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and len('" & GOV_Values(1) & "') > 7"

                    x = ExecuteSQL2(mainQry, spErr, sqlRow)
                End If
                'Stop
                'what if its less than 7??
                If Len(GOV_Values(1)) <= 7 Then
                    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(2) & "',a.Termination_Date,  " & _
                    "'QHS', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'QHS', a.RefF8, a.RefEI, a.RefSY,  " & _
                    "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(1) & "',7), a.contract2, 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                    "FROM " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers a " & _
                    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and len('" & GOV_Values(1) & "') <= 7"

                    x = ExecuteSQL2(mainQry, spErr, sqlRow)
                End If
            End If

            GOVTIN.MoveNext
            Wend
'20140219 - end if
        End If

    End If

End Function
Function QHS_lookup_discounts()
'20151013 - start
'we dont care if it's hcfa or ub, could be either
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

If UCase(STRCLIENT_CODE) = "PSE006" Then

    '20140219 - differentiate between HCFA and UBs
    'do the UB check
    'If Left(Right(GS_8, 5), 3) = "223" Or Left(Right(GS_8, 5), 3) = "096" Then

    If npConn.State = adStateOpen Then npConn.Close

    If GOVTIN.State = adStateOpen Then GOVTIN.Close

    mainQry = "select distinct [85_SSN_TIN] " & _
    "from " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers "

    GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic

    While Not GOVTIN.EOF
    If GOV_Values.State = adStateOpen Then GOV_Values.Close

    mainQry = "select top 1 ExternalDBs.dbo.QHS_TIN_Discounts.TIN, Upper(ExternalDBs.dbo.QHS_TIN_Discounts.Contract), ExternalDBs.dbo.QHS_TIN_Discounts.Effective_Date " & _
    "from ExternalDBs.dbo.QHS_TIN_Discounts " & _
    "where ExternalDBs.dbo.QHS_TIN_Discounts.[TIN] = '" & GOVTIN(0) & "' " & _
    "and ExternalDBs.dbo.QHS_TIN_Discounts.Contract_or_Discount = 'D' "

    GOV_Values.Open mainQry, shConn, adOpenStatic, adLockOptimistic

        If Not GOV_Values.EOF Then

        'Stop
                    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(2) & "',a.Termination_Date,  " & _
                    "'QHS', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'SEHN', a.RefF8, a.RefEI, a.RefSY,  " & _
                    "a.NPI, a.PPO_Plan, 'D', a.panel, '', 'C', '" & GOV_Values(1) & "', a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                    "FROM " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers a " & _
                    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' "

                    x = ExecuteSQL2(mainQry, spErr, sqlRow)
        End If

        GOVTIN.MoveNext
        Wend
        '20140219 - end if
    End If

If UCase(STRCLIENT_CODE) = "PSE006" Then
'We did the Discount, now if it's X
If npConn.State = adStateOpen Then npConn.Close

    If GOVTIN.State = adStateOpen Then GOVTIN.Close

    mainQry = "select distinct [85_SSN_TIN] " & _
    "from " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers "

    GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic

    While Not GOVTIN.EOF
    If GOV_Values.State = adStateOpen Then GOV_Values.Close

    mainQry = "select top 1 ExternalDBs.dbo.QHS_TIN_Discounts.TIN, Upper(ExternalDBs.dbo.QHS_TIN_Discounts.Contract), ExternalDBs.dbo.QHS_TIN_Discounts.Effective_Date " & _
    "from ExternalDBs.dbo.QHS_TIN_Discounts " & _
    "where ExternalDBs.dbo.QHS_TIN_Discounts.[TIN] = '" & GOVTIN(0) & "' " & _
    "and ExternalDBs.dbo.QHS_TIN_Discounts.Contract_or_Discount = 'X' "

    GOV_Values.Open mainQry, shConn, adOpenStatic, adLockOptimistic

        If Not GOV_Values.EOF Then

        'Stop
                    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(2) & "',a.Termination_Date,  " & _
                    "'QHS', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'SEHN', a.RefF8, a.RefEI, a.RefSY,  " & _
                    "a.NPI, a.PPO_Plan, 'X', a.panel, '', 'N', '0.000', a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                    "FROM " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers a " & _
                    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' "

                    x = ExecuteSQL2(mainQry, spErr, sqlRow)
        End If

        GOVTIN.MoveNext
        Wend
        '20140219 - end if
    End If


'20151013 - end
End Function
Function QHS_lookup_NPI()
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

If UCase(STRCLIENT_CODE) = "PSE006" Then


If npConn.State = adStateOpen Then npConn.Close

If GOVTIN.State = adStateOpen Then GOVTIN.Close

mainQry = "select distinct [82_NPI] " & _
          "from " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
          "where PPO_Code = 'QHS' "

GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close

mainQry = "select top 1 ExternalDBs.dbo.QHS_NPI.NPI, Upper(ExternalDBs.dbo.QHS_NPI.Contract) " & _
          "from ExternalDBs.dbo.QHS_NPI " & _
          "where ExternalDBs.dbo.QHS_NPI.[NPI] = '" & GOVTIN(0) & "' "

GOV_Values.Open mainQry, shConn, adOpenStatic, adLockOptimistic

If Not GOV_Values.EOF Then

If Len(GOV_Values(1)) > 7 Then
mainQry = "Update " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
    "set PPO_Code = 'QHS', Pricing = 'C', " & _
    "contract = left('" & GOV_Values(1) & "',7), " & _
    "contract2 = right('" & GOV_Values(1) & "',len('" & GOV_Values(1) & "') - 7), " & _
    "contract_style = 'O' " & _
    "where [82_NPI] = '" & GOVTIN(0) & "' AND PPO_Code = 'QHS' and len('" & GOV_Values(1) & "') > 7 "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    End If
    'Stop
    'what if its less than 7??
If Len(GOV_Values(1)) <= 7 Then
mainQry = "Update " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
    "set PPO_Code = 'QHS', Pricing = 'C', " & _
    "contract = '" & GOV_Values(1) & "', " & _
    "contract2 = '', " & _
    "contract_style = 'O' " & _
    "where [82_NPI] = '" & GOVTIN(0) & "' AND PPO_Code = 'QHS' and len('" & GOV_Values(1) & "') <= 7 "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    End If
End If

GOVTIN.MoveNext
Wend
'20140219 - end if
End If
End Function
Function COX_lookup()
'20230616 - this is for COX lookup for PSE only.  We will be using the same logic as the SEHN_Lookup, but adjusting for COX.
'20170227 - added this SEHN_Lookup, renamed the orig as SEHN_Lookup_old.  This has the new logic in place for PSE
'20131231
'20140530 - added in to get the effective date from QHS_TIN
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

If UCase(STRCLIENT_CODE) = "PSE006" Then

    '20140219 - differentiate between HCFA and UBs
    'do the HCFA check
    If Left(Right(GS_8, 5), 3) = "222" Or Left(Right(GS_8, 5), 3) = "098" Then

        If npConn.State = adStateOpen Then npConn.Close

        If GOVTIN.State = adStateOpen Then GOVTIN.Close

        mainQry = "select distinct [85_SSN_TIN] " & _
        "from " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers "

        GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic

        While Not GOVTIN.EOF
        If GOV_Values.State = adStateOpen Then GOV_Values.Close

        mainQry = "select top 1 ExternalDBs.dbo.COX_Tin.TIN, Upper(ExternalDBs.dbo.COX_Tin.Contract), ExternalDBs.dbo.COX_Tin.Effective_Date " & _
        "from ExternalDBs.dbo.COX_Tin " & _
        "where ExternalDBs.dbo.COX_Tin.[TIN] = '" & GOVTIN(0) & "' " & _
        "and ExternalDBs.dbo.COX_Tin.UB_HCFA = 'HCFA' " & _
        "and ExternalDBs.dbo.COX_Tin.Contract_or_Discount = 'C' "

        GOV_Values.Open mainQry, shConn, adOpenStatic, adLockOptimistic

        If Not GOV_Values.EOF Then

            If Len(GOV_Values(1)) > 7 Then
                    'mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(2) & "',a.Termination_Date,  " & _
                    "'COX', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'COX', a.RefF8, a.RefEI, a.RefSY,  " & _
                    "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(1) & "',7), right('" & GOV_Values(1) & "',len('" & GOV_Values(1) & "') - 7), 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                    "FROM " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers a " & _
                    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and len('" & GOV_Values(1) & "') > 7"
                    
                    '20180411 - we want to use our view
                    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(2) & "',a.Termination_Date,  " & _
                    "'COX', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'COX', a.RefF8, a.RefEI, a.RefSY,  " & _
                    "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(1) & "',7), right('" & GOV_Values(1) & "',len('" & GOV_Values(1) & "') - 7), 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                    "FROM [View_secondary_edi_providers_" & STRCLIENT_CODE & "] a " & _
                    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and len('" & GOV_Values(1) & "') > 7"

                    x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If
                'Stop
                'what if its less than 7??
            If Len(GOV_Values(1)) <= 7 Then
                    'mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(2) & "',a.Termination_Date,  " & _
                    "'COX', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'COX', a.RefF8, a.RefEI, a.RefSY,  " & _
                    "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(1) & "',7), a.contract2, 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                    "FROM " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers a " & _
                    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and len('" & GOV_Values(1) & "') <= 7"
                    
                    '20180411 - we want to use our view:  [View_secondary_edi_providers_" & STRCLIENT_CODE & "]
                    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(2) & "',a.Termination_Date,  " & _
                    "'COX', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'COX', a.RefF8, a.RefEI, a.RefSY,  " & _
                    "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(1) & "',7), a.contract2, 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                    "FROM [View_secondary_edi_providers_" & STRCLIENT_CODE & "] a " & _
                    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and len('" & GOV_Values(1) & "') <= 7"
                    x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If
        End If

        GOVTIN.MoveNext
        Wend
'20140219 - end if
    End If

'20170112 - COX has UB fees that need to be applied
If Left(Right(GS_8, 5), 3) <> "222" And Left(Right(GS_8, 5), 3) <> "098" Then

        If npConn.State = adStateOpen Then npConn.Close

        If GOVTIN.State = adStateOpen Then GOVTIN.Close

        mainQry = "select distinct [85_SSN_TIN] " & _
        "from " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers "

        GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic

        While Not GOVTIN.EOF
        If GOV_Values.State = adStateOpen Then GOV_Values.Close

        mainQry = "select top 1 ExternalDBs.dbo.COX_Tin.TIN, Upper(ExternalDBs.dbo.COX_Tin.Contract), ExternalDBs.dbo.COX_Tin.Effective_Date " & _
        "from ExternalDBs.dbo.COX_Tin " & _
        "where ExternalDBs.dbo.COX_Tin.[TIN] = '" & GOVTIN(0) & "' " & _
        "and ExternalDBs.dbo.COX_Tin.UB_HCFA = 'UB' " & _
        "and ExternalDBs.dbo.COX_Tin.Contract_or_Discount = 'T' "

        GOV_Values.Open mainQry, shConn, adOpenStatic, adLockOptimistic

        If Not GOV_Values.EOF Then

                    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(2) & "',a.Termination_Date,  " & _
                    "'COX', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'COX', a.RefF8, a.RefEI, a.RefSY,  " & _
                    "a.NPI, a.PPO_Plan, 'T', 'M', '" & GOV_Values(1) & "', 'N', '0.00',  a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                    "FROM [View_secondary_edi_providers_" & STRCLIENT_CODE & "] a " & _
                    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' "

                    x = ExecuteSQL2(mainQry, spErr, sqlRow)
        End If

        GOVTIN.MoveNext
        Wend
'20140219 - end if
    End If

'20170112 - end of UB COX fees application
'20170112 - COX has HCFA fees that need to be applied
If Left(Right(GS_8, 5), 3) = "222" Or Left(Right(GS_8, 5), 3) = "098" Then

        If npConn.State = adStateOpen Then npConn.Close

        If GOVTIN.State = adStateOpen Then GOVTIN.Close

        mainQry = "select distinct [85_SSN_TIN] " & _
        "from " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers "

        GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic

        While Not GOVTIN.EOF
        If GOV_Values.State = adStateOpen Then GOV_Values.Close

        mainQry = "select top 1 ExternalDBs.dbo.COX_Tin.TIN, Upper(ExternalDBs.dbo.COX_Tin.Contract), ExternalDBs.dbo.COX_Tin.Effective_Date " & _
        "from ExternalDBs.dbo.COX_Tin " & _
        "where ExternalDBs.dbo.COX_Tin.[TIN] = '" & GOVTIN(0) & "' " & _
        "and ExternalDBs.dbo.COX_Tin.UB_HCFA = 'HCFA' " & _
        "and ExternalDBs.dbo.COX_Tin.Contract_or_Discount = 'T' "

        GOV_Values.Open mainQry, shConn, adOpenStatic, adLockOptimistic

        If Not GOV_Values.EOF Then

                    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(2) & "',a.Termination_Date,  " & _
                    "'COX', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'COX', a.RefF8, a.RefEI, a.RefSY,  " & _
                    "a.NPI, a.PPO_Plan, 'T', 'M', '" & GOV_Values(1) & "', 'N', '0.00',  a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                    "FROM [View_secondary_edi_providers_" & STRCLIENT_CODE & "] a " & _
                    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' "

                    x = ExecuteSQL2(mainQry, spErr, sqlRow)
        End If

        GOVTIN.MoveNext
        Wend
'20140219 - end if
    End If

'20170112 - end of HCFA COX fees application


'20170109 - we never accounted for UB contacts:
If Left(Right(GS_8, 5), 3) <> "222" And Left(Right(GS_8, 5), 3) <> "098" Then

        If npConn.State = adStateOpen Then npConn.Close

        If GOVTIN.State = adStateOpen Then GOVTIN.Close

        mainQry = "select distinct [85_SSN_TIN] " & _
        "from " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers "

        GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic

        While Not GOVTIN.EOF
        If GOV_Values.State = adStateOpen Then GOV_Values.Close

        mainQry = "select top 1 ExternalDBs.dbo.COX_Tin.TIN, Upper(ExternalDBs.dbo.COX_Tin.Contract), ExternalDBs.dbo.COX_Tin.Effective_Date " & _
        "from ExternalDBs.dbo.COX_Tin " & _
        "where ExternalDBs.dbo.COX_Tin.[TIN] = '" & GOVTIN(0) & "' " & _
        "and ExternalDBs.dbo.COX_Tin.UB_HCFA = 'UB' " & _
        "and ExternalDBs.dbo.COX_Tin.Contract_or_Discount = 'C' "

        GOV_Values.Open mainQry, shConn, adOpenStatic, adLockOptimistic

        If Not GOV_Values.EOF Then

            If Len(GOV_Values(1)) > 7 Then
                    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(2) & "',a.Termination_Date,  " & _
                    "'COX', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'COX', a.RefF8, a.RefEI, a.RefSY,  " & _
                    "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(1) & "',7), right('" & GOV_Values(1) & "',len('" & GOV_Values(1) & "') - 7), 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                    "FROM [View_secondary_edi_providers_" & STRCLIENT_CODE & "] a " & _
                    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and len('" & GOV_Values(1) & "') > 7"

                    x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If
                'Stop
                'what if its less than 7??
            If Len(GOV_Values(1)) <= 7 Then
                    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(2) & "',a.Termination_Date,  " & _
                    "'COX', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'COX', a.RefF8, a.RefEI, a.RefSY,  " & _
                    "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(1) & "',7), a.contract2, 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                    "FROM [View_secondary_edi_providers_" & STRCLIENT_CODE & "] a " & _
                    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and len('" & GOV_Values(1) & "') <= 7"

                    x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If
        End If

        GOVTIN.MoveNext
        Wend
'20140219 - end if
    End If

'20170109 - end of UB contracts

'Since we have discounts, we need to check for those as well
'20140219 - differentiate between HCFA and UBs
    'do the HCFA check
    If Left(Right(GS_8, 5), 3) = "222" Or Left(Right(GS_8, 5), 3) = "098" Then

        If npConn.State = adStateOpen Then npConn.Close

        If GOVTIN.State = adStateOpen Then GOVTIN.Close

        mainQry = "select distinct [85_SSN_TIN] " & _
        "from " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers where ppo_code <> 'COX' "

        GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic

        While Not GOVTIN.EOF
        If GOV_Values.State = adStateOpen Then GOV_Values.Close

        mainQry = "select top 1 ExternalDBs.dbo.COX_Tin.TIN, Upper(ExternalDBs.dbo.COX_Tin.Contract), ExternalDBs.dbo.COX_Tin.Effective_Date " & _
        "from ExternalDBs.dbo.COX_Tin " & _
        "where ExternalDBs.dbo.COX_Tin.[TIN] = '" & GOVTIN(0) & "' " & _
        "and ExternalDBs.dbo.COX_Tin.UB_HCFA = 'HCFA' " & _
        "and ExternalDBs.dbo.COX_Tin.Contract_or_Discount = 'D' "

        GOV_Values.Open mainQry, shConn, adOpenStatic, adLockOptimistic

            If Not GOV_Values.EOF Then

                'If Len(GOV_Values(1)) < 7 Then
                    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(2) & "',a.Termination_Date,  " & _
                    "'COX', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'COX', a.RefF8, a.RefEI, a.RefSY,  " & _
                    "a.NPI, a.PPO_Plan, 'D', a.panel, '', 'C', '" & GOV_Values(1) & "', a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                    "FROM [View_secondary_edi_providers_" & STRCLIENT_CODE & "] a " & _
                    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' "

                    x = ExecuteSQL2(mainQry, spErr, sqlRow)
                'End If

            End If

            GOVTIN.MoveNext
            Wend
'20140219 - end if
        End If
'20170109 - never did discount for UB's
    If Left(Right(GS_8, 5), 3) <> "222" And Left(Right(GS_8, 5), 3) <> "098" Then

        If npConn.State = adStateOpen Then npConn.Close

        If GOVTIN.State = adStateOpen Then GOVTIN.Close

        mainQry = "select distinct [85_SSN_TIN] " & _
        "from " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers where ppo_code <> 'COX' "

        GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic

        While Not GOVTIN.EOF
        If GOV_Values.State = adStateOpen Then GOV_Values.Close

        mainQry = "select top 1 ExternalDBs.dbo.COX_Tin.TIN, Upper(ExternalDBs.dbo.COX_Tin.Contract), ExternalDBs.dbo.COX_Tin.Effective_Date " & _
        "from ExternalDBs.dbo.COX_Tin " & _
        "where ExternalDBs.dbo.COX_Tin.[TIN] = '" & GOVTIN(0) & "' " & _
        "and ExternalDBs.dbo.COX_Tin.UB_HCFA = 'UB' " & _
        "and ExternalDBs.dbo.COX_Tin.Contract_or_Discount = 'D' "

        GOV_Values.Open mainQry, shConn, adOpenStatic, adLockOptimistic

            If Not GOV_Values.EOF Then

                'If Len(GOV_Values(1)) < 7 Then
                    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(2) & "',a.Termination_Date,  " & _
                    "'COX', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'COX', a.RefF8, a.RefEI, a.RefSY,  " & _
                    "a.NPI, a.PPO_Plan, 'D', a.panel, '', 'C', '" & GOV_Values(1) & "', a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                    "FROM [View_secondary_edi_providers_" & STRCLIENT_CODE & "] a " & _
                    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' "

                    x = ExecuteSQL2(mainQry, spErr, sqlRow)
                'End If

            End If

            GOVTIN.MoveNext
            Wend
'20140219 - end if
        End If

'20170109 - end of discount for UBs
'end discount check

    End If

End Function

Function SEHN_lookup()
'20170227 - added this SEHN_Lookup, renamed the orig as SEHN_Lookup_old.  This has the new logic in place for PSE
'20131231
'20140530 - added in to get the effective date from QHS_TIN
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

If UCase(STRCLIENT_CODE) = "PSE006" Then

'Stop
'20180412 - lets not drop it
'mainQry = "drop VIEW [dbo].[View_secondary_edi_providers_" & STRCLIENT_CODE & "]"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'If spErr Like "*Cannot drop*" Then spErr = ""


'shConn.Execute "CREATE VIEW [dbo].[View_secondary_edi_providers_" & STRCLIENT_CODE & "] AS " & _
               "select * from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers where bli_key in ( " & _
               "select min(bli_key) " & _
               "From " & STRCLIENT_CODE & ".dbo.secondary_edi_providers " & _
               "group by bli_id) "
'Stop

    '20140219 - differentiate between HCFA and UBs
    'do the HCFA check
    If Left(Right(GS_8, 5), 3) = "222" Or Left(Right(GS_8, 5), 3) = "098" Then

        If npConn.State = adStateOpen Then npConn.Close

        If GOVTIN.State = adStateOpen Then GOVTIN.Close

        mainQry = "select distinct [85_SSN_TIN] " & _
        "from " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers "

        GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic

        While Not GOVTIN.EOF
        If GOV_Values.State = adStateOpen Then GOV_Values.Close

        mainQry = "select top 1 ExternalDBs.dbo.SEHN_Tin.TIN, Upper(ExternalDBs.dbo.SEHN_Tin.Contract), ExternalDBs.dbo.SEHN_Tin.Effective_Date " & _
        "from ExternalDBs.dbo.SEHN_Tin " & _
        "where ExternalDBs.dbo.SEHN_Tin.[TIN] = '" & GOVTIN(0) & "' " & _
        "and ExternalDBs.dbo.SEHN_Tin.UB_HCFA = 'HCFA' " & _
        "and ExternalDBs.dbo.SEHN_Tin.Contract_or_Discount = 'C' "

        GOV_Values.Open mainQry, shConn, adOpenStatic, adLockOptimistic

        If Not GOV_Values.EOF Then

            If Len(GOV_Values(1)) > 7 Then
                    'mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(2) & "',a.Termination_Date,  " & _
                    "'SEHN', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'SEHN', a.RefF8, a.RefEI, a.RefSY,  " & _
                    "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(1) & "',7), right('" & GOV_Values(1) & "',len('" & GOV_Values(1) & "') - 7), 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                    "FROM " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers a " & _
                    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and len('" & GOV_Values(1) & "') > 7"
                    
                    '20180411 - we want to use our view
                    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(2) & "',a.Termination_Date,  " & _
                    "'SEHN', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'SEHN', a.RefF8, a.RefEI, a.RefSY,  " & _
                    "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(1) & "',7), right('" & GOV_Values(1) & "',len('" & GOV_Values(1) & "') - 7), 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                    "FROM [View_secondary_edi_providers_" & STRCLIENT_CODE & "] a " & _
                    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and len('" & GOV_Values(1) & "') > 7"

                    x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If
                'Stop
                'what if its less than 7??
            If Len(GOV_Values(1)) <= 7 Then
                    'mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(2) & "',a.Termination_Date,  " & _
                    "'SEHN', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'SEHN', a.RefF8, a.RefEI, a.RefSY,  " & _
                    "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(1) & "',7), a.contract2, 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                    "FROM " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers a " & _
                    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and len('" & GOV_Values(1) & "') <= 7"
                    
                    '20180411 - we want to use our view:  [View_secondary_edi_providers_" & STRCLIENT_CODE & "]
                    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(2) & "',a.Termination_Date,  " & _
                    "'SEHN', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'SEHN', a.RefF8, a.RefEI, a.RefSY,  " & _
                    "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(1) & "',7), a.contract2, 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                    "FROM [View_secondary_edi_providers_" & STRCLIENT_CODE & "] a " & _
                    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and len('" & GOV_Values(1) & "') <= 7"
                    x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If
        End If

        GOVTIN.MoveNext
        Wend
'20140219 - end if
    End If

'20170112 - SEHN has UB fees that need to be applied
If Left(Right(GS_8, 5), 3) <> "222" And Left(Right(GS_8, 5), 3) <> "098" Then

        If npConn.State = adStateOpen Then npConn.Close

        If GOVTIN.State = adStateOpen Then GOVTIN.Close

        mainQry = "select distinct [85_SSN_TIN] " & _
        "from " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers "

        GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic

        While Not GOVTIN.EOF
        If GOV_Values.State = adStateOpen Then GOV_Values.Close

        mainQry = "select top 1 ExternalDBs.dbo.SEHN_Tin.TIN, Upper(ExternalDBs.dbo.SEHN_Tin.Contract), ExternalDBs.dbo.SEHN_Tin.Effective_Date " & _
        "from ExternalDBs.dbo.SEHN_Tin " & _
        "where ExternalDBs.dbo.SEHN_Tin.[TIN] = '" & GOVTIN(0) & "' " & _
        "and ExternalDBs.dbo.SEHN_Tin.UB_HCFA = 'UB' " & _
        "and ExternalDBs.dbo.SEHN_Tin.Contract_or_Discount = 'T' "

        GOV_Values.Open mainQry, shConn, adOpenStatic, adLockOptimistic

        If Not GOV_Values.EOF Then

                    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(2) & "',a.Termination_Date,  " & _
                    "'SEHN', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'SEHN', a.RefF8, a.RefEI, a.RefSY,  " & _
                    "a.NPI, a.PPO_Plan, 'T', 'M', '" & GOV_Values(1) & "', 'N', '0.00',  a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                    "FROM [View_secondary_edi_providers_" & STRCLIENT_CODE & "] a " & _
                    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' "

                    x = ExecuteSQL2(mainQry, spErr, sqlRow)
        End If

        GOVTIN.MoveNext
        Wend
'20140219 - end if
    End If

'20170112 - end of UB SEHN fees application
'20170112 - SEHN has HCFA fees that need to be applied
If Left(Right(GS_8, 5), 3) = "222" Or Left(Right(GS_8, 5), 3) = "098" Then

        If npConn.State = adStateOpen Then npConn.Close

        If GOVTIN.State = adStateOpen Then GOVTIN.Close

        mainQry = "select distinct [85_SSN_TIN] " & _
        "from " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers "

        GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic

        While Not GOVTIN.EOF
        If GOV_Values.State = adStateOpen Then GOV_Values.Close

        mainQry = "select top 1 ExternalDBs.dbo.SEHN_Tin.TIN, Upper(ExternalDBs.dbo.SEHN_Tin.Contract), ExternalDBs.dbo.SEHN_Tin.Effective_Date " & _
        "from ExternalDBs.dbo.SEHN_Tin " & _
        "where ExternalDBs.dbo.SEHN_Tin.[TIN] = '" & GOVTIN(0) & "' " & _
        "and ExternalDBs.dbo.SEHN_Tin.UB_HCFA = 'HCFA' " & _
        "and ExternalDBs.dbo.SEHN_Tin.Contract_or_Discount = 'T' "

        GOV_Values.Open mainQry, shConn, adOpenStatic, adLockOptimistic

        If Not GOV_Values.EOF Then

                    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(2) & "',a.Termination_Date,  " & _
                    "'SEHN', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'SEHN', a.RefF8, a.RefEI, a.RefSY,  " & _
                    "a.NPI, a.PPO_Plan, 'T', 'M', '" & GOV_Values(1) & "', 'N', '0.00',  a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                    "FROM [View_secondary_edi_providers_" & STRCLIENT_CODE & "] a " & _
                    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' "

                    x = ExecuteSQL2(mainQry, spErr, sqlRow)
        End If

        GOVTIN.MoveNext
        Wend
'20140219 - end if
    End If

'20170112 - end of HCFA SEHN fees application


'20170109 - we never accounted for UB contacts:
If Left(Right(GS_8, 5), 3) <> "222" And Left(Right(GS_8, 5), 3) <> "098" Then

        If npConn.State = adStateOpen Then npConn.Close

        If GOVTIN.State = adStateOpen Then GOVTIN.Close

        mainQry = "select distinct [85_SSN_TIN] " & _
        "from " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers "

        GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic

        While Not GOVTIN.EOF
        If GOV_Values.State = adStateOpen Then GOV_Values.Close

        mainQry = "select top 1 ExternalDBs.dbo.SEHN_Tin.TIN, Upper(ExternalDBs.dbo.SEHN_Tin.Contract), ExternalDBs.dbo.SEHN_Tin.Effective_Date " & _
        "from ExternalDBs.dbo.SEHN_Tin " & _
        "where ExternalDBs.dbo.SEHN_Tin.[TIN] = '" & GOVTIN(0) & "' " & _
        "and ExternalDBs.dbo.SEHN_Tin.UB_HCFA = 'UB' " & _
        "and ExternalDBs.dbo.SEHN_Tin.Contract_or_Discount = 'C' "

        GOV_Values.Open mainQry, shConn, adOpenStatic, adLockOptimistic

        If Not GOV_Values.EOF Then

            If Len(GOV_Values(1)) > 7 Then
                    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(2) & "',a.Termination_Date,  " & _
                    "'SEHN', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'SEHN', a.RefF8, a.RefEI, a.RefSY,  " & _
                    "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(1) & "',7), right('" & GOV_Values(1) & "',len('" & GOV_Values(1) & "') - 7), 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                    "FROM [View_secondary_edi_providers_" & STRCLIENT_CODE & "] a " & _
                    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and len('" & GOV_Values(1) & "') > 7"

                    x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If
                'Stop
                'what if its less than 7??
            If Len(GOV_Values(1)) <= 7 Then
                    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(2) & "',a.Termination_Date,  " & _
                    "'SEHN', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'SEHN', a.RefF8, a.RefEI, a.RefSY,  " & _
                    "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(1) & "',7), a.contract2, 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                    "FROM [View_secondary_edi_providers_" & STRCLIENT_CODE & "] a " & _
                    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and len('" & GOV_Values(1) & "') <= 7"

                    x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If
        End If

        GOVTIN.MoveNext
        Wend
'20140219 - end if
    End If

'20170109 - end of UB contracts

'Since we have discounts, we need to check for those as well
'20140219 - differentiate between HCFA and UBs
    'do the HCFA check
    If Left(Right(GS_8, 5), 3) = "222" Or Left(Right(GS_8, 5), 3) = "098" Then

        If npConn.State = adStateOpen Then npConn.Close

        If GOVTIN.State = adStateOpen Then GOVTIN.Close

        mainQry = "select distinct [85_SSN_TIN] " & _
        "from " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers where ppo_code <> 'SEHN' "

        GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic

        While Not GOVTIN.EOF
        If GOV_Values.State = adStateOpen Then GOV_Values.Close

        mainQry = "select top 1 ExternalDBs.dbo.SEHN_Tin.TIN, Upper(ExternalDBs.dbo.SEHN_Tin.Contract), ExternalDBs.dbo.SEHN_Tin.Effective_Date " & _
        "from ExternalDBs.dbo.SEHN_Tin " & _
        "where ExternalDBs.dbo.SEHN_Tin.[TIN] = '" & GOVTIN(0) & "' " & _
        "and ExternalDBs.dbo.SEHN_Tin.UB_HCFA = 'HCFA' " & _
        "and ExternalDBs.dbo.SEHN_Tin.Contract_or_Discount = 'D' "

        GOV_Values.Open mainQry, shConn, adOpenStatic, adLockOptimistic

            If Not GOV_Values.EOF Then

                'If Len(GOV_Values(1)) < 7 Then
                    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(2) & "',a.Termination_Date,  " & _
                    "'SEHN', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'SEHN', a.RefF8, a.RefEI, a.RefSY,  " & _
                    "a.NPI, a.PPO_Plan, 'D', a.panel, '', 'C', '" & GOV_Values(1) & "', a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                    "FROM [View_secondary_edi_providers_" & STRCLIENT_CODE & "] a " & _
                    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' "

                    x = ExecuteSQL2(mainQry, spErr, sqlRow)
                'End If

            End If

            GOVTIN.MoveNext
            Wend
'20140219 - end if
        End If
'20170109 - never did discount for UB's
    If Left(Right(GS_8, 5), 3) <> "222" And Left(Right(GS_8, 5), 3) <> "098" Then

        If npConn.State = adStateOpen Then npConn.Close

        If GOVTIN.State = adStateOpen Then GOVTIN.Close

        mainQry = "select distinct [85_SSN_TIN] " & _
        "from " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers where ppo_code <> 'SEHN' "

        GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic

        While Not GOVTIN.EOF
        If GOV_Values.State = adStateOpen Then GOV_Values.Close

        mainQry = "select top 1 ExternalDBs.dbo.SEHN_Tin.TIN, Upper(ExternalDBs.dbo.SEHN_Tin.Contract), ExternalDBs.dbo.SEHN_Tin.Effective_Date " & _
        "from ExternalDBs.dbo.SEHN_Tin " & _
        "where ExternalDBs.dbo.SEHN_Tin.[TIN] = '" & GOVTIN(0) & "' " & _
        "and ExternalDBs.dbo.SEHN_Tin.UB_HCFA = 'UB' " & _
        "and ExternalDBs.dbo.SEHN_Tin.Contract_or_Discount = 'D' "

        GOV_Values.Open mainQry, shConn, adOpenStatic, adLockOptimistic

            If Not GOV_Values.EOF Then

                'If Len(GOV_Values(1)) < 7 Then
                    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(2) & "',a.Termination_Date,  " & _
                    "'SEHN', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'SEHN', a.RefF8, a.RefEI, a.RefSY,  " & _
                    "a.NPI, a.PPO_Plan, 'D', a.panel, '', 'C', '" & GOV_Values(1) & "', a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                    "FROM [View_secondary_edi_providers_" & STRCLIENT_CODE & "] a " & _
                    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' "

                    x = ExecuteSQL2(mainQry, spErr, sqlRow)
                'End If

            End If

            GOVTIN.MoveNext
            Wend
'20140219 - end if
        End If

'20170109 - end of discount for UBs
'end discount check

    End If

End Function
Function SEHN_lookup_NPI()
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

If UCase(STRCLIENT_CODE) = "PSE006" Then


If npConn.State = adStateOpen Then npConn.Close

If GOVTIN.State = adStateOpen Then GOVTIN.Close

mainQry = "select distinct [82_NPI] " & _
          "from " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
          "where PPO_Code = 'SEHN' "

GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close

mainQry = "select top 1 ExternalDBs.dbo.SEHN_NPI.NPI, Upper(ExternalDBs.dbo.SEHN_NPI.Contract) " & _
          "from ExternalDBs.dbo.SEHN_NPI " & _
          "where ExternalDBs.dbo.SEHN_NPI.[NPI] = '" & GOVTIN(0) & "' "

GOV_Values.Open mainQry, shConn, adOpenStatic, adLockOptimistic

If Not GOV_Values.EOF Then

If Len(GOV_Values(1)) > 7 Then
mainQry = "Update " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
    "set PPO_Code = 'SEHN', Pricing = 'C', " & _
    "contract = left('" & GOV_Values(1) & "',7), " & _
    "contract2 = right('" & GOV_Values(1) & "',len('" & GOV_Values(1) & "') - 7), " & _
    "contract_style = 'O' " & _
    "where [82_NPI] = '" & GOVTIN(0) & "' AND PPO_Code = 'SEHN' and len('" & GOV_Values(1) & "') > 7 "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    End If
    'Stop
    'what if its less than 7??
If Len(GOV_Values(1)) <= 7 Then
mainQry = "Update " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
    "set PPO_Code = 'SEHN', Pricing = 'C', " & _
    "contract = '" & GOV_Values(1) & "', " & _
    "contract2 = '', " & _
    "contract_style = 'O' " & _
    "where [82_NPI] = '" & GOVTIN(0) & "' AND PPO_Code = 'SEHN' and len('" & GOV_Values(1) & "') <= 7 "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    End If
End If

GOVTIN.MoveNext
Wend
'20140219 - end if
End If
End Function

Function SEHN_lookup_old()
'20131231
'20140530 - added in to get the effective date from QHS_TIN
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

If UCase(STRCLIENT_CODE) = "PSE006" Then

    '20140219 - differentiate between HCFA and UBs
    'do the HCFA check
    If Left(Right(GS_8, 5), 3) = "222" Or Left(Right(GS_8, 5), 3) = "098" Then

        If npConn.State = adStateOpen Then npConn.Close

        If GOVTIN.State = adStateOpen Then GOVTIN.Close

        mainQry = "select distinct [85_SSN_TIN] " & _
        "from " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers "

        GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic

        While Not GOVTIN.EOF
        If GOV_Values.State = adStateOpen Then GOV_Values.Close

        mainQry = "select top 1 ExternalDBs.dbo.SEHN_Tin.TIN, Upper(ExternalDBs.dbo.SEHN_Tin.Contract), ExternalDBs.dbo.SEHN_Tin.Effective_Date " & _
        "from ExternalDBs.dbo.SEHN_Tin " & _
        "where ExternalDBs.dbo.SEHN_Tin.[TIN] = '" & GOVTIN(0) & "' " & _
        "and ExternalDBs.dbo.SEHN_Tin.UB_HCFA = 'HCFA' " & _
        "and ExternalDBs.dbo.SEHN_Tin.Contract_or_Discount = 'C' "

        GOV_Values.Open mainQry, shConn, adOpenStatic, adLockOptimistic

            If Not GOV_Values.EOF Then

                If Len(GOV_Values(1)) > 7 Then
                    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(2) & "',a.Termination_Date,  " & _
                    "'SEHN', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'SEHN', a.RefF8, a.RefEI, a.RefSY,  " & _
                    "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(1) & "',7), right('" & GOV_Values(1) & "',len('" & GOV_Values(1) & "') - 7), 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                    "FROM " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers a " & _
                    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and len('" & GOV_Values(1) & "') > 7"

                    x = ExecuteSQL2(mainQry, spErr, sqlRow)
                End If
                'Stop
                'what if its less than 7??
                If Len(GOV_Values(1)) <= 7 Then
                    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(2) & "',a.Termination_Date,  " & _
                    "'SEHN', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'SEHN', a.RefF8, a.RefEI, a.RefSY,  " & _
                    "a.NPI, a.PPO_Plan, 'C', a.panel, '', 'N', '0.00',  left('" & GOV_Values(1) & "',7), a.contract2, 'O', a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                    "FROM " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers a " & _
                    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' and len('" & GOV_Values(1) & "') <= 7"

                    x = ExecuteSQL2(mainQry, spErr, sqlRow)
                End If
            End If

            GOVTIN.MoveNext
            Wend
'20140219 - end if
        End If

'Since we have discounts, we need to check for those as well
'20140219 - differentiate between HCFA and UBs
    'do the HCFA check
    If Left(Right(GS_8, 5), 3) = "222" Or Left(Right(GS_8, 5), 3) = "098" Then

        If npConn.State = adStateOpen Then npConn.Close

        If GOVTIN.State = adStateOpen Then GOVTIN.Close

        mainQry = "select distinct [85_SSN_TIN] " & _
        "from " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers where ppo_code <> 'SEHN' "

        GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic

        While Not GOVTIN.EOF
        If GOV_Values.State = adStateOpen Then GOV_Values.Close

        mainQry = "select top 1 ExternalDBs.dbo.SEHN_Tin.TIN, Upper(ExternalDBs.dbo.SEHN_Tin.Contract), ExternalDBs.dbo.SEHN_Tin.Effective_Date " & _
        "from ExternalDBs.dbo.SEHN_Tin " & _
        "where ExternalDBs.dbo.SEHN_Tin.[TIN] = '" & GOVTIN(0) & "' " & _
        "and ExternalDBs.dbo.SEHN_Tin.UB_HCFA = 'HCFA' " & _
        "and ExternalDBs.dbo.SEHN_Tin.Contract_or_Discount = 'D' "

        GOV_Values.Open mainQry, shConn, adOpenStatic, adLockOptimistic

            If Not GOV_Values.EOF Then

                'If Len(GOV_Values(1)) < 7 Then
                    mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers " & _
                    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
                    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
                    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, NetPay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
                    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], REF_D9) " & _
                    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
                    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
                    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(2) & "',a.Termination_Date,  " & _
                    "'SEHN', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
                    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
                    "a.Client_code, a.In_file, a.NetPay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, a.Service_To, 'SEHN', a.RefF8, a.RefEI, a.RefSY,  " & _
                    "a.NPI, a.PPO_Plan, 'D', a.panel, '', 'C', '" & GOV_Values(1) & "', a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
                    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.Ref_D9 " & _
                    "FROM " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers a " & _
                    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' "

                    x = ExecuteSQL2(mainQry, spErr, sqlRow)
                'End If

            End If

            GOVTIN.MoveNext
            Wend
'20140219 - end if
        End If
'end discount check

    End If

End Function
Function Secondary_Iroute_Logic()

If flgIRoute = "Y" Then
    mainQry = "DELETE FROM " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers " & _
        "WHERE rtrim(ltrim(bli_id)) + rtrim(ltrim(isnull(ppo_code,space(0)))) " & _
        "+ rtrim(ltrim(isnull(effective_date,space(0)))) " & _
        "+ rtrim(ltrim(isnull(termination_date,space(0))))IN" & _
        "(SELECT rtrim(ltrim(bli_id)) + rtrim(ltrim(isnull(ppo_code,space(0)))) " & _
        "+ rtrim(ltrim(isnull(effective_date,space(0)))) " & _
        "+ rtrim(ltrim(isnull(termination_date,space(0))))" & _
        "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers WHERE lookup_result LIKE '%exact%' AND " & _
        "(release_flag is null OR release_flag<>'Not_Released'))"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
 '   If Len(spErr) > 0 Then GoTo SP_SQL_Error
' Set inbound ppo code back to original
    mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET PPO_Code = Original_PPO"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'    If Len(spErr) > 0 Then GoTo SP_SQL_Error
' De-dupe Temp_Secondary
    mainQry = "DELETE FROM " & STRCLIENT_CODE & ".dbo.Temp_Secondary WHERE temp_key NOT IN(" & _
        "Select min(temp_key) From " & STRCLIENT_CODE & ".dbo.Temp_Secondary Group By bli,ppo)"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'    If Len(spErr) > 0 Then GoTo SP_SQL_Error
' Update repricing info in Secondary_EDI_Providers in case it was duped out
    mainQry = "UPDATE s SET s.ppo_code=t.ppo, s.spec_code=t.spec, s.effective_date=eff, s.termination_date=trm, s.pricing=t.pricing, " & _
        "s.panel=t.panel, s.sched=t.sched, s.dtype=t.dtype, s.drate=t.drate, s.contract=t.contract, s.contract2=t.contract2, s.contract_style=t.contract_style, " & _
        "s.lookup_result=t.lookup, s.release_flag=t.release FROM " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers s JOIN " & STRCLIENT_CODE & ".dbo.Temp_Secondary t ON " & _
        "rtrim(ltrim(s.bli_id)) + rtrim(ltrim(isnull(s.ppo_code,space(0))))=" & _
        "rtrim(ltrim(t.bli)) + rtrim(ltrim(isnull(t.ppo,space(0))))"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'    If Len(spErr) > 0 Then GoTo SP_SQL_Error
    mainQry = "UPDATE c SET c.new_ppo=s.ppo_code, c.spec_code=s.spec_code, c.effective_date=s.effective_date, c.termination_date=s.termination_date, c.pricing=s.pricing, " & _
        "c.panel=s.panel, c.dtype=s.dtype, c.drate=s.drate, c.contract=s.contract, c.contract2=s.contract2, c.contract_style=s.contract_style " & _
        "FROM " & STRCLIENT_CODE & ".dbo.chekka c JOIN " & STRCLIENT_CODE & ".dbo.secondary_edi_providers s ON " & _
        "c.bli_key=s.bli_key"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If

End Function

Function FindDataErrors()

Dim x As Integer
Dim rscol, rsmodal, rscol1, rsmodal1
Dim SQL As String
Dim i, J, nRows As Integer

'20121012 - Got stuck in a loop, need to mark recreate errors as ""
flgRecreateErrors = ""
flgFaRecreateErrors = ""

'   '20130614 - for KYH (or any WLT client) we are getting error with key on possible bad
'   'and processor has to "repair" then say ok.  If we have 85 office populated, key should create correctly
''   If flgClientBilling = "3" Or flgClientBilling = "2" Then
'   If (flgClientBilling = "3" Or flgClientBilling = "2") And flgClient_Export_Format = "WLT" Then
'      mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.secondary_edi_providers SET [85_last_org]= FA_Last_Org " & _
'        "where [85_last_org] is null or len(ltrim(rtrim([85_last_org]))) = 0"
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'   End If
'   '20130614 - end

' Checking the external databases for Provider data
'DJS - 20090915 - broke this out, to "1" and "2", added "3"
If flgClientBilling = "1" Or flgClientBilling = "4" Then
'20210305 - making it call the DPV version
'x = ExecuteSP("ErrorCheck" & "'" & strDB & "'", spErr)
x = ExecuteSP("ErrorCheck_DPV" & "'" & strDB & "'", spErr)
End If

If flgClientBilling = "2" Then
'not confirmed below
'20210305 - making it call the DPV version
'x = ExecuteSP("ErrorCheck_FA" & "'" & strDB & "'", spErr)
x = ExecuteSP("ErrorCheck_FA_DPV" & "'" & strDB & "'", spErr)
End If

If flgClientBilling = "3" Then
'not confirmed below

'20190920 - if UAG, use the WLT error check, that includes the FA office name check.
If UCase(STRCLIENT_CODE) = "UNITEDAG" Then
'20210305 - making it call the DPV version
    'x = ExecuteSP("ErrorCheck_FA3_WLT" & "'" & strDB & "'", spErr)
    x = ExecuteSP("ErrorCheck_FA3_WLT_DPV" & "'" & strDB & "'", spErr)
Else
    'x = ExecuteSP("ErrorCheck_FA3" & "'" & strDB & "'", spErr)
    '20200717 - this flag is new for recs that are getting the full TIN in their key
    If flgFullTinInKey = "Y" Then
    '20200907 - we need to differentiate between Shasta
        If UCase(STRCLIENT_CODE) = "SHASTAADMIN" Then
        '20210305 - making it call the DPV version
        'x = ExecuteSP("ErrorCheck_FA3_20200709_flgFullTinInKey" & "'" & strDB & "'", spErr)
        x = ExecuteSP("ErrorCheck_FA3_20200709_flgFullTinInKey_DPV" & "'" & strDB & "'", spErr)
        Else
        '20210305 - making it call the DPV version
        'x = ExecuteSP("ErrorCheck_FA3_20200709_flgFullTinInKey_25" & "'" & strDB & "'", spErr)
        x = ExecuteSP("ErrorCheck_FA3_20200709_flgFullTinInKey_25_DPV" & "'" & strDB & "'", spErr)
        End If
    Else
        '20210305 - making it call the DPV version
        'x = ExecuteSP("ErrorCheck_FA3_20200709" & "'" & strDB & "'", spErr)
        x = ExecuteSP("ErrorCheck_FA3_20200709_DPV" & "'" & strDB & "'", spErr)
    End If
End If
End If

'end DJS - 20090915


'20200709 - Ignore our special key assignment
'since ShastaAdmin (and other clients) could be getting custom key assignment, we want to make sure those dont come up as potential bad recs
'Select @SQL = 'UPDATE '+ @DBName + '.dbo.Secondary_EDI_Providers SET err_type=isnull(err_type,space(0)) + ''BLI'', err_resolution=2
'        WHERE (bli_id is null OR
'        len([bli_id])<15 OR
'        patindex(''%[^0-9A-Z]%'',[bli_id])>0)
'        AND err_resolution IN(0,2,3) '

'20200709

'   '20130614 - for KYH (or any WLT client) we are getting error with key on possible bad
'   'and processor has to "repair" then say ok.  If we have 85 office populated, key should create correctly
''   If flgClientBilling = "3" Or flgClientBilling = "2" Then
'   If (flgClientBilling = "3" Or flgClientBilling = "2") And flgClient_Export_Format = "WLT" Then
'   mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.secondary_edi_providers SET [85_last_org]= '' " & _
'        "where ([85_last_org] = FA_Last_Org) and ([85_Addr1] is null or len(ltrim(rtrim([85_Addr1]))) = '0')"
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'   End If
'   '20130614 - end

SQL = "Select count(BLI_Key) FROM " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers " & _
        "Where Err_resolution = 2 and err_type not like 'fa%'"
x = ExecuteSQL(SQL, rscol, rsmodal)
If Trim(rscol(0, 0)) > 0 Then
    Screen.MousePointer = vbDefault
    '20150702

mainQry = "drop table " & STRCLIENT_CODE & ".dbo.Temp_Error_Records "
      x = ExecuteSQL2(mainQry, spErr, sqlRow)
If spErr Like "*Cannot drop*" Then spErr = ""

    'cntErrors = 0
    mainQry = "select * into " & STRCLIENT_CODE & ".dbo.Temp_Error_Records " & _
              "from " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers " & _
              "Where Err_resolution = 2 "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'    frmNewErrorScreen.Show 1
'    Screen.MousePointer = vbHourglass
    
    '20150702
    frmDataErr.Show 1
    'frmDataErrors_2017.Show 1
    'Stop
    
    '20170405
    'cntErrors = sqlRow
    'frmDataErrors_2017.Show 1
    Screen.MousePointer = vbHourglass
End If

'20121203
'20121031 - VBA addition
If flgClientBilling = "3" Then 'Or flgClient_Export_Format = "VBA" Then
    'DJS - 20090813 - added from BSY prog
    SQL = "Select count(BLI_Key) FROM " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers " & _
        "Where Err_resolution = 2 and Err_Type like 'FA%'"
    x = ExecuteSQL(SQL, rscol, rsmodal)
    If Trim(rscol(0, 0)) > 0 Then
        Screen.MousePointer = vbDefault
        frmFaDataErr.Show 1
        Screen.MousePointer = vbHourglass
    End If
'end 20090813 addition
End If
'20121203 - end

'20150630 - need to blank err_type where we have err_resolution = 0
 mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET err_type = '' " & _
        "where err_resolution = '0' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20150630 - end

If flgRecreateErrors = "Y" Then
    'mainQry = "DROP TABLE ##reprocess"
    'x = ExecuteSQL2(mainQry, spErr, sqlRow)

    'GoTo Re_Process
    Call Repopulate_Inbound_or_Set_Secondary
    ReDoFlag = "N"
End If
If flgFaRecreateErrors = "Y" Then
    'mainQry = "DROP TABLE ##reprocess"
    'x = ExecuteSQL2(mainQry, spErr, sqlRow)

    'GoTo Re_Process
    Call Repopulate_Inbound_or_Set_Secondary
    ReDoFlag = "N"
End If

'20130214
If ReDoFlag = "Y" Then
'20210517 - in here is when we ended up creating location keys
    Call Repopulate_Inbound_or_Set_Secondary
End If

'20130118 - comment out - doing 3 queries above..
'If flgClientBilling = "3" Then
'    'DJS - 20090813 - added from BSY prog
'    SQL = "Select count(BLI_Key) FROM " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers " & _
'        "Where Err_resolution = 2 and Err_Type like 'FA%'"
'    x = ExecuteSQL(SQL, rscol, rsmodal)
'    If Trim(rscol(0, 0)) > 0 Then
'        Screen.MousePointer = vbDefault
'        frmFaDataErr.Show 1
'        Screen.MousePointer = vbHourglass
'    End If
'end 20090813 addition
'End If

'20170919
If UCase(STRCLIENT_CODE) = "UNIFIEDLIFE" Then
'20170919 - we need to update snapshot as well
            SQL = "Update s " & _
            "set s.bli_id = i.bli_id " & _
            "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers_snapshot s join " & STRCLIENT_CODE & ".dbo.inbound_edi_providers i on s.pos = i.pos " & _
            "where i.bli_id is not null  "
            x = ExecuteSQL2(SQL, spErr, sqlRow)
            
'20171002 - we need to record our errors in the table instead of losing them
'        SQL = "INSERT INTO BLIerror (in_file,client_code,err_type,claim_num,facility,lname,fname," & _
        "addr1,addr2,city,state,zip,[zip4],FA_addr1,FA_addr2,FA_city,FA_state,FA_zip,tin,bli_error,ppo,eff_date,trm_date, REF_D9, telephone) " & _
        "Select '" & inputFile & "','" & STRCLIENT_CODE & "',s.err_type,s.claim_num,e.fac_name,e.[Last Name],e.[First Name]," & _
        "e.addr1,e.addr2,e.city,e.state,e.zip,e.[zip+4],e.[bill addr1],e.[bill addr2],e.[bill city],e.[bill state],e.[bill zip],e.tin,e.[Prov ID],e.ppo,e.[eff date],e.[trm date], e.REF_D9, e.phone " & _
        "FROM " & STRCLIENT_CODE & ".dbo.Eldorado1 e JOIN " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers s ON " & _
        "e.[Prov ID]=rtrim(left(s.BLI_ID,20)) WHERE e.[Prov Id] LIKE '%BLIerr%'"
'       x = ExecuteSQL2(SQL, spErr, sqlRow)
'20171002 - end

            SQL = "Update s " & _
            "set s.rendering_key = '', " & _
            "s.location_key = '', " & _
            "s.final_key = '' " & _
            "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers_snapshot s " & _
            "where s.bli_id LIKE '%BLIerr%'  "
            x = ExecuteSQL2(SQL, spErr, sqlRow)
End If '20170919 END

FindDataErrors_Exit:
    Screen.MousePointer = vbDefault
    Exit Function

FindDataErrors_Error:
    x = Error_Message("Finding Data Errors Failed")
    GoTo FindDataErrors_Exit
End Function
Function FindDifferentTinsSameKey_Error()
'20180530 - this is where we will assign our actual error code
Dim mainQry As String

Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset

Dim rsTinDontMatch As New ADODB.Recordset

Dim x As Integer
Dim rscol, rsmodal, rscol1, rsmodal1
Dim SQL As String
Dim i, J, nRows As Integer


'20180209 - we have to have this query for ACS b/c their "BLUE" files hit a different database.
If UCase(STRCLIENT_CODE) = "ACS158" And flgPrePend_PRV = "BLUE_" Then
    SQL = "select i.[85_ssn_tin] as I_85_SSN_Tin, i.bli_id, e.[85_ssn_tin] as E_85_SSN_TIN from " & _
      " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers i join " & STRCLIENT_CODE & ".dbo.edi_providers_BLUE e on " & _
      " i.bli_id = E.bli_id And i.[85_ssn_tin] <> E.[85_ssn_tin] "
Else
    SQL = "select i.[85_ssn_tin] as I_85_SSN_Tin, i.bli_id, e.[85_ssn_tin] as E_85_SSN_TIN from " & _
      " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers i join " & STRCLIENT_CODE & ".dbo.edi_providers e on " & _
      " i.bli_id = E.bli_id And i.[85_ssn_tin] <> E.[85_ssn_tin] "
End If

    rsTinDontMatch.Open SQL, shConn, adOpenStatic, adLockOptimistic
    While Not rsTinDontMatch.EOF
'    If Not rsTinDontMatch.EOF Then
        
            SQL = "INSERT INTO BLIerror (in_file,client_code,err_type,claim_num,facility,lname,fname," & _
            "addr1,addr2,city,state,zip,[zip4],FA_addr1,FA_addr2,FA_city,FA_state,FA_zip,tin,bli_error,ppo,eff_date,trm_date, REF_D9, telephone, comments) " & _
            "Select '" & inputFile & "','" & STRCLIENT_CODE & "','TRANSPOSED_TIN',i.claim_num,i.[85_last_org],i.[82_last_org],i.[82_first]," & _
            "i.[zp4_addr1],isnull(i.[zp4_addr2],space(0)),i.zp4_city,i.zp4_state,i.zp4_zip,i.zp4_zip4,i.[zp4_addr1_fa],isnull(i.[zp4_leftovers_fa],space(0)),i.zp4_city_fa,i.zp4_state_fa,i.zp4_zip_fa,i.[85_ssn_tin],'BLIerrTransTIN',i.ppo_code,i.effective_date,i.termination_date, i.REF_D9, i.tel_number, " & _
            "'The tin from the claim, " & rsTinDontMatch(0) & ", does not match the tin from matched provider in database " & rsTinDontMatch(2) & " '   " & _
            "FROM " & STRCLIENT_CODE & ".dbo.inbound_edi_providers i " & _
            "where i.[85_ssn_tin] = '" & rsTinDontMatch(0) & "' "
            x = ExecuteSQL2(SQL, spErr, sqlRow)
    
        SQL = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
              "set bli_id = 'BLIerrTransTIN', err_resolution = '99' " & _
              "where [85_ssn_tin] = '" & rsTinDontMatch(0) & "' and bli_id = '" & rsTinDontMatch(1) & "' "
            x = ExecuteSQL2(SQL, spErr, sqlRow)
    
    '20180620 - we did not have the logic to update secondary when we have same key w/ diff tin
    'this allowed the claim to be marked as bad, but the provider snuck thru to output.
        SQL = "update " & STRCLIENT_CODE & ".dbo.secondary_edi_providers " & _
              "set bli_id = 'BLIerrTransTIN', err_resolution = '99' " & _
              "where [85_ssn_tin] = '" & rsTinDontMatch(0) & "' and bli_id = '" & rsTinDontMatch(1) & "' "
            x = ExecuteSQL2(SQL, spErr, sqlRow)
    
        rsTinDontMatch.MoveNext
    Wend
'    End If
    rsTinDontMatch.Close

'20180601 - now lets check to see if there is a diff in the right 4 (creating a new key)
'20180209 - we have to have this query for ACS b/c their "BLUE" files hit a different database.
'20180606 - had to add i.bli_key to ensure that we get the individual entry
If UCase(STRCLIENT_CODE) = "ACS158" And flgPrePend_PRV = "BLUE_" Then
    SQL = "select i.[85_ssn_tin] as I_85_SSN_Tin, i.bli_id, e.[85_ssn_tin] as E_85_SSN_TIN, i.bli_key from " & _
      " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers i join " & STRCLIENT_CODE & ".dbo.edi_providers_BLUE e on " & _
      " i.bli_id = E.bli_id And i.[85_ssn_tin] <> E.[85_ssn_tin] "
Else
    SQL = "select i.[85_ssn_tin] as I_85_SSN_Tin, i.bli_id, e.[85_ssn_tin] as E_85_SSN_TIN, i.bli_key from " & _
      " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers i join " & STRCLIENT_CODE & ".dbo.edi_providers e on " & _
      " right(i.bli_id, len(i.bli_id) - 4) = right(E.bli_id, len(E.bli_id) - 4) And left(i.[85_ssn_tin], 5) = left(E.[85_ssn_tin], 5) And i.[85_ssn_tin] <> E.[85_ssn_tin] "
End If

    rsTinDontMatch.Open SQL, shConn, adOpenStatic, adLockOptimistic
    While Not rsTinDontMatch.EOF
'    If Not rsTinDontMatch.EOF Then
        '20180606 - added and bli_id = '" & rsTinDontMatch(1) & "' and bli_key = '" & rsTinDontMatch(3) & "' to get the key and not all recs
        'with that tin, and the bli_key is the rec we are on
            SQL = "INSERT INTO BLIerror (in_file,client_code,err_type,claim_num,facility,lname,fname," & _
            "addr1,addr2,city,state,zip,[zip4],FA_addr1,FA_addr2,FA_city,FA_state,FA_zip,tin,bli_error,ppo,eff_date,trm_date, REF_D9, telephone, comments) " & _
            "Select '" & inputFile & "','" & STRCLIENT_CODE & "','TRANSPOSED_TIN',i.claim_num,i.[85_last_org],i.[82_last_org],i.[82_first]," & _
            "i.[zp4_addr1],isnull(i.[zp4_addr2],space(0)),i.zp4_city,i.zp4_state,i.zp4_zip,i.zp4_zip4,i.[zp4_addr1_fa],isnull(i.[zp4_leftovers_fa],space(0)),i.zp4_city_fa,i.zp4_state_fa,i.zp4_zip_fa,i.[85_ssn_tin],'BLIerrTransTIN',i.ppo_code,i.effective_date,i.termination_date, i.REF_D9, i.tel_number, " & _
            "'The tin from the claim, " & rsTinDontMatch(0) & ", does not match the tin from matched provider in database " & rsTinDontMatch(2) & " '   " & _
            "FROM " & STRCLIENT_CODE & ".dbo.inbound_edi_providers i " & _
            "where i.[85_ssn_tin] = '" & rsTinDontMatch(0) & "' and bli_id = '" & rsTinDontMatch(1) & "' and bli_key = '" & rsTinDontMatch(3) & "' "
            x = ExecuteSQL2(SQL, spErr, sqlRow)
    
    '20180606 - adding and bli_key = '" & rsTinDontMatch(3) & "' to make sure that we are updating the right key
        SQL = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
              "set bli_id = 'BLIerrTransTIN', err_resolution = '99' " & _
              "where [85_ssn_tin] = '" & rsTinDontMatch(0) & "' and bli_id = '" & rsTinDontMatch(1) & "' and bli_key = '" & rsTinDontMatch(3) & "' "
            x = ExecuteSQL2(SQL, spErr, sqlRow)
    
'20180601 - we need to add that bad key to secondary also
'20180606 - adding and bli_key = '" & rsTinDontMatch(3) & "'
        SQL = "update " & STRCLIENT_CODE & ".dbo.secondary_edi_providers " & _
              "set bli_id = 'BLIerrTransTIN', err_resolution = '99' " & _
              "where [85_ssn_tin] = '" & rsTinDontMatch(0) & "' and bli_id = '" & rsTinDontMatch(1) & "' and bli_key = '" & rsTinDontMatch(3) & "' "
            x = ExecuteSQL2(SQL, spErr, sqlRow)
'20180601 - end
        rsTinDontMatch.MoveNext
    Wend
'    End If
    rsTinDontMatch.Close
'20180601 - end


'20180530
    SQL = "Update s SET err_resolution = '99' " & _
            "FROM " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers s JOIN " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers i ON " & _
            "s.BLI_key=i.BLI_key " & _
            "WHERE i.Err_resolution IN(99)"
    x = ExecuteSQL2(SQL, spErr, sqlRow)
'20180530 - end
'FindDataErrors_Exit:
    Screen.MousePointer = vbDefault
    Exit Function

'FindDataErrors_Error:
'    x = Error_Message("Finding Data Errors Failed")
'    GoTo FindDataErrors_Exit
End Function

Function FindDifferentTinsSameKey()

Dim mainQry As String

Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset

Dim rsTinDontMatch As New ADODB.Recordset

Dim x As Integer
Dim rscol, rsmodal, rscol1, rsmodal1
Dim SQL As String
Dim i, J, nRows As Integer


'20180209 - we have to have this query for ACS b/c their "BLUE" files hit a different database.
If UCase(STRCLIENT_CODE) = "ACS158" And flgPrePend_PRV = "BLUE_" Then
    SQL = "select i.[85_ssn_tin] as I_85_SSN_Tin, i.bli_id, e.[85_ssn_tin] as E_85_SSN_TIN from " & _
      " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers i join " & STRCLIENT_CODE & ".dbo.edi_providers_BLUE e on " & _
      " i.bli_id = E.bli_id And i.[85_ssn_tin] <> E.[85_ssn_tin] "
Else
    SQL = "select i.[85_ssn_tin] as I_85_SSN_Tin, i.bli_id, e.[85_ssn_tin] as E_85_SSN_TIN from " & _
      " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers i join " & STRCLIENT_CODE & ".dbo.edi_providers e on " & _
      " i.bli_id = E.bli_id And i.[85_ssn_tin] <> E.[85_ssn_tin] "
End If

    rsTinDontMatch.Open SQL, shConn, adOpenStatic, adLockOptimistic
    While Not rsTinDontMatch.EOF
'    If Not rsTinDontMatch.EOF Then
        
        
            SQL = "INSERT INTO BLIerror (in_file,client_code,err_type,claim_num,facility,lname,fname," & _
            "addr1,addr2,city,state,zip,[zip4],FA_addr1,FA_addr2,FA_city,FA_state,FA_zip,tin,bli_error,ppo,eff_date,trm_date, REF_D9, telephone, comments) " & _
            "Select '" & inputFile & "','" & STRCLIENT_CODE & "','TRANSPOSED_TIN',i.claim_num,i.[85_last_org],i.[82_last_org],i.[82_first]," & _
            "i.[zp4_addr1],isnull(i.[zp4_addr2],space(0)),i.zp4_city,i.zp4_state,i.zp4_zip,i.zp4_zip4,i.[zp4_addr1_fa],isnull(i.[zp4_leftovers_fa],space(0)),i.zp4_city_fa,i.zp4_state_fa,i.zp4_zip_fa,i.[85_ssn_tin],i.bli_id,left(i.ppo_code,10),i.effective_date,i.termination_date, i.REF_D9, i.tel_number, " & _
            "'The tin from the claim, " & rsTinDontMatch(0) & ", does not match the tin from matched provider in database " & rsTinDontMatch(2) & " '   " & _
            "FROM " & STRCLIENT_CODE & ".dbo.inbound_edi_providers i " & _
            "where i.[85_ssn_tin] = '" & rsTinDontMatch(0) & "' "
            x = ExecuteSQL2(SQL, spErr, sqlRow)
    
        rsTinDontMatch.MoveNext
    Wend
'    End If
    rsTinDontMatch.Close

'FindDataErrors_Exit:
    Screen.MousePointer = vbDefault
    Exit Function

'FindDataErrors_Error:
'    x = Error_Message("Finding Data Errors Failed")
'    GoTo FindDataErrors_Exit
'next :  flgAlertDifferentOfficeSameKey
End Function
Function AlertDifferentOfficeSameKey()

Dim mainQry As String

Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset

Dim rsTinDontMatch As New ADODB.Recordset

Dim x As Integer
Dim rscol, rsmodal, rscol1, rsmodal1
Dim SQL As String
Dim i, J, nRows As Integer


'20180209 - we have to have this query for ACS b/c their "BLUE" files hit a different database.
If UCase(STRCLIENT_CODE) = "ACS158" And flgPrePend_PRV = "BLUE_" Then
    SQL = "select i.[85_ssn_tin] as I_85_SSN_Tin, i.bli_id, e.[85_ssn_tin] as E_85_SSN_TIN from " & _
      " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers i join " & STRCLIENT_CODE & ".dbo.edi_providers_BLUE e on " & _
      " i.bli_id = E.bli_id And i.[85_ssn_tin] <> E.[85_ssn_tin] "
Else
    'If export_format = luminx Then
        SQL = "select left(i.[85_ssn_tin],30) as I_85_SSN_Tin, i.bli_id, e.[85_ssn_tin] as E_85_SSN_TIN from " & _
          " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers i join " & STRCLIENT_CODE & ".dbo.edi_providers e on " & _
          " i.bli_id = E.bli_id And i.[85_ssn_tin] <> E.[85_ssn_tin] "
    'End If
End If

    rsTinDontMatch.Open SQL, shConn, adOpenStatic, adLockOptimistic
    While Not rsTinDontMatch.EOF
'    If Not rsTinDontMatch.EOF Then
        
        
            SQL = "INSERT INTO BLIerror (in_file,client_code,err_type,claim_num,facility,lname,fname," & _
            "addr1,addr2,city,state,zip,[zip4],FA_addr1,FA_addr2,FA_city,FA_state,FA_zip,tin,bli_error,ppo,eff_date,trm_date, REF_D9, telephone, comments) " & _
            "Select '" & inputFile & "','" & STRCLIENT_CODE & "','TRANSPOSED_TIN',i.claim_num,i.[85_last_org],i.[82_last_org],i.[82_first]," & _
            "i.[zp4_addr1],isnull(i.[zp4_addr2],space(0)),i.zp4_city,i.zp4_state,i.zp4_zip,i.zp4_zip4,i.[zp4_addr1_fa],isnull(i.[zp4_leftovers_fa],space(0)),i.zp4_city_fa,i.zp4_state_fa,i.zp4_zip_fa,i.[85_ssn_tin],i.bli_id,left(i.ppo_code,10),i.effective_date,i.termination_date, i.REF_D9, i.tel_number, " & _
            "'The tin from the claim, " & rsTinDontMatch(0) & ", does not match the tin from matched provider in database " & rsTinDontMatch(2) & " '   " & _
            "FROM " & STRCLIENT_CODE & ".dbo.inbound_edi_providers i " & _
            "where i.[85_ssn_tin] = '" & rsTinDontMatch(0) & "' "
            x = ExecuteSQL2(SQL, spErr, sqlRow)
    
        rsTinDontMatch.MoveNext
    Wend
'    End If
    rsTinDontMatch.Close

'20180601 - now lets check to see if there is a diff in the right 4 (creating a new key)
'20180209 - we have to have this query for ACS b/c their "BLUE" files hit a different database.
'20180606 - had to add i.bli_key to ensure that we get the individual entry
If UCase(STRCLIENT_CODE) = "ACS158" And flgPrePend_PRV = "BLUE_" Then
    SQL = "select i.[85_ssn_tin] as I_85_SSN_Tin, i.bli_id, e.[85_ssn_tin] as E_85_SSN_TIN, i.bli_key from " & _
      " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers i join " & STRCLIENT_CODE & ".dbo.edi_providers_BLUE e on " & _
      " i.bli_id = E.bli_id And i.[85_ssn_tin] <> E.[85_ssn_tin] "
Else
    SQL = "select i.[85_ssn_tin] as I_85_SSN_Tin, i.bli_id, e.[85_ssn_tin] as E_85_SSN_TIN, i.bli_key from " & _
      " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers i join " & STRCLIENT_CODE & ".dbo.edi_providers e on " & _
      " right(i.bli_id, len(i.bli_id) - 4) = right(E.bli_id, len(E.bli_id) - 4) And left(i.[85_ssn_tin], 5) = left(E.[85_ssn_tin], 5) And i.[85_ssn_tin] <> E.[85_ssn_tin] "
End If

    rsTinDontMatch.Open SQL, shConn, adOpenStatic, adLockOptimistic
    While Not rsTinDontMatch.EOF
'    If Not rsTinDontMatch.EOF Then
        '20180606 - added and bli_id = '" & rsTinDontMatch(1) & "' and bli_key = '" & rsTinDontMatch(3) & "' to get the key and not all recs
        'with that tin, and the bli_key is the rec we are on
            SQL = "INSERT INTO BLIerror (in_file,client_code,err_type,claim_num,facility,lname,fname," & _
            "addr1,addr2,city,state,zip,[zip4],FA_addr1,FA_addr2,FA_city,FA_state,FA_zip,tin,bli_error,ppo,eff_date,trm_date, REF_D9, telephone, comments) " & _
            "Select '" & inputFile & "','" & STRCLIENT_CODE & "','TRANSPOSED_TIN',i.claim_num,i.[85_last_org],i.[82_last_org],i.[82_first]," & _
            "i.[zp4_addr1],isnull(i.[zp4_addr2],space(0)),i.zp4_city,i.zp4_state,i.zp4_zip,i.zp4_zip4,i.[zp4_addr1_fa],isnull(i.[zp4_leftovers_fa],space(0)),i.zp4_city_fa,i.zp4_state_fa,i.zp4_zip_fa,i.[85_ssn_tin],'BLIerrTransTIN',i.ppo_code,i.effective_date,i.termination_date, i.REF_D9, i.tel_number, " & _
            "'The tin from the claim, " & rsTinDontMatch(0) & ", does not match the tin from matched provider in database " & rsTinDontMatch(2) & " '   " & _
            "FROM " & STRCLIENT_CODE & ".dbo.inbound_edi_providers i " & _
            "where i.[85_ssn_tin] = '" & rsTinDontMatch(0) & "' and bli_id = '" & rsTinDontMatch(1) & "' and bli_key = '" & rsTinDontMatch(3) & "' "
            x = ExecuteSQL2(SQL, spErr, sqlRow)
    
    '20180606 - adding and bli_key = '" & rsTinDontMatch(3) & "' to make sure that we are updating the right key
        SQL = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
              "set bli_id = 'BLIerrTransTIN', err_resolution = '99' " & _
              "where [85_ssn_tin] = '" & rsTinDontMatch(0) & "' and bli_id = '" & rsTinDontMatch(1) & "' and bli_key = '" & rsTinDontMatch(3) & "' "
            x = ExecuteSQL2(SQL, spErr, sqlRow)
    
'20180601 - we need to add that bad key to secondary also
'20180606 - adding and bli_key = '" & rsTinDontMatch(3) & "'
        SQL = "update " & STRCLIENT_CODE & ".dbo.secondary_edi_providers " & _
              "set bli_id = 'BLIerrTransTIN', err_resolution = '99' " & _
              "where [85_ssn_tin] = '" & rsTinDontMatch(0) & "' and bli_id = '" & rsTinDontMatch(1) & "' and bli_key = '" & rsTinDontMatch(3) & "' "
            x = ExecuteSQL2(SQL, spErr, sqlRow)
'20180601 - end
        rsTinDontMatch.MoveNext
    Wend
'    End If
    rsTinDontMatch.Close
'20180601 - end


'20180530
    SQL = "Update s SET err_resolution = '99' " & _
            "FROM " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers s JOIN " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers i ON " & _
            "s.BLI_key=i.BLI_key " & _
            "WHERE i.Err_resolution IN(99)"
    x = ExecuteSQL2(SQL, spErr, sqlRow)
'20180530 - end
'FindDataErrors_Exit:
    Screen.MousePointer = vbDefault
    Exit Function

'FindDataErrors_Error:
'    x = Error_Message("Finding Data Errors Failed")
'    GoTo FindDataErrors_Exit
End Function
Function Report_Unconfirmed_Addresses()
'20180412

Dim mainQry As String

Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset

Dim rsTinDontMatch As New ADODB.Recordset

Dim x As Integer
Dim rscol, rsmodal, rscol1, rsmodal1
Dim SQL As String
Dim i, J, nRows As Integer


'20180209 - we have to have this query for ACS b/c their "BLUE" files hit a different database.
'If UCase(STRCLIENT_CODE) = "ACS158" And flgPrePend_PRV = "BLUE_" Then
'    SQL = "select i.[85_ssn_tin] as I_85_SSN_Tin, i.bli_id, e.[85_ssn_tin] as E_85_SSN_TIN from " & _
'      " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers i join " & STRCLIENT_CODE & ".dbo.edi_providers_BLUE e on " & _
'      " i.bli_id = E.bli_id And i.[85_ssn_tin] <> E.[85_ssn_tin] "
'Else
'    SQL = "select i.[85_ssn_tin] as I_85_SSN_Tin, i.bli_id, e.[85_ssn_tin] as E_85_SSN_TIN from " & _
'      " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers i join " & STRCLIENT_CODE & ".dbo.edi_providers e on " & _
'      " i.bli_id = E.bli_id And i.[85_ssn_tin] <> E.[85_ssn_tin] "
'End If
            
'20181105 - and client is not JPFARLEY
'If flgClient_Export_Format = "VBA" And UCase(STRCLIENT_CODE) <> "JPFARLEY" Then
If flgClient_Export_Format = "VBA" And UCase(STRCLIENT_CODE) <> "JPFARLEY" And UCase(STRCLIENT_CODE) <> "PERFORMANCEHEALTH" And UCase(STRCLIENT_CODE) <> "PARAGON" Then
    SQL = "Update i SET comments = 'Bill_Addr_Unconfirmed' " & _
            "FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers_SHL i " & _
            "WHERE ((len(ltrim(rtrim(i.zp4_billingaddress1))) > 1 and i.zp4_billingdpvconfirm not in('D','S','Y')) or  " & _
            "(len(ltrim(rtrim(i.zp4_billingaddress1))) > 1 and i.zp4_billingdpvconfirm is null)) and " & _
            "(len(ltrim(rtrim(i.comments))) = 0 or i.comments is null)"
    x = ExecuteSQL2(SQL, spErr, sqlRow)
    SQL = "Update i SET comments = 'PayTo_Addr_Unconfirmed' " & _
            "FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers_SHL i " & _
            "WHERE ((len(ltrim(rtrim(i.zp4_paytoaddress1))) > 1 and i.zp4_paytodpvconfirm not in('D','S','Y')) or  " & _
            "(len(ltrim(rtrim(i.zp4_paytoaddress1))) > 1 and i.zp4_paytodpvconfirm is null)) and " & _
            "(len(ltrim(rtrim(i.comments))) = 0 or i.comments is null)"
    x = ExecuteSQL2(SQL, spErr, sqlRow)
    SQL = "Update i SET comments = 'Service_Addr_Unconfirmed' " & _
            "FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers_SHL i " & _
            "WHERE ((len(ltrim(rtrim(i.zp4_locationaddress1))) > 1 and i.zp4_locationdpvconfirm not in('D','S','Y')) or  " & _
            "(len(ltrim(rtrim(i.zp4_locationaddress1))) > 1 and i.zp4_locationdpvconfirm is null)) and " & _
            "(len(ltrim(rtrim(i.comments))) = 0 or i.comments is null)"
    x = ExecuteSQL2(SQL, spErr, sqlRow)
    
    SQL = "Update i SET err_type = s.comments " & _
            "FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers i JOIN " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_shl s ON " & _
            "i.BLI_key=s.BLI_key " & _
            "WHERE len(s.comments) > 1 and (i.err_type is null or len(ltrim(rtrim(i.err_type))) = '0' or i.err_resolution = '1') "
    x = ExecuteSQL2(SQL, spErr, sqlRow)
    
    SQL = "Update s SET s.comments = '' " & _
            "FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers_shl s JOIN " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers i ON " & _
            "i.BLI_key=s.BLI_key " & _
            "WHERE s.comments <> i.err_type "
    x = ExecuteSQL2(SQL, spErr, sqlRow)
    
Else
    SQL = "Update i SET i.err_type = 'Bill_Addr_Unconfirmed', i.err_resolution = '90' " & _
            "FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers i " & _
            "WHERE ((len(ltrim(rtrim(i.zp4_addr1))) > 1 and i.zp4_dpvconfirm not in('D','S','Y')) or  " & _
            "(len(ltrim(rtrim(i.zp4_addr1))) > 1 and i.zp4_dpvconfirm is null)) and " & _
            "(len(ltrim(rtrim(i.err_type))) = 0 or i.err_type is null or i.err_resolution = '1')"
    x = ExecuteSQL2(SQL, spErr, sqlRow)
    SQL = "Update i SET err_type = 'Loc_Addr_Unconfirmed', i.err_resolution = '90'  " & _
            "FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers i " & _
            "WHERE ((len(ltrim(rtrim(i.zp4_addr1_fa))) > 1 and i.zp4_dpvconfirm_fa not in('D','S','Y')) or  " & _
            "(len(ltrim(rtrim(i.zp4_addr1_FA))) > 1 and i.zp4_dpvconfirm_fa is null)) and " & _
            "(len(ltrim(rtrim(i.err_type))) = 0 or i.err_type is null or i.err_resolution = '1')"
    x = ExecuteSQL2(SQL, spErr, sqlRow)
End If
'    rsTinDontMatch.Open SQL, shConn, adOpenStatic, adLockOptimistic
'    While Not rsTinDontMatch.EOF
'    If Not rsTinDontMatch.EOF Then
        
'    SQL = "Update i SET err_type = 'Bill_Addr_Unconfirmed' " & _
'            "FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers i " & _
'            "WHERE i.err_type is null or len(ltrim(rtrim(i.err_type)) = 0 "
'    x = ExecuteSQL2(SQL, spErr, sqlRow)
    
'    SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET err_type = 'REQ' " & _
'          "WHERE err_resolution = '99' "
'    x = ExecuteSQL2(SQL, spErr, sqlRow)
    
'    SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers SET err_type = 'REQ' " & _
'          "WHERE err_resolution = '99' "
'    x = ExecuteSQL2(SQL, spErr, sqlRow)
    
'20181105 - and client is not JPFARLEY
'If flgClient_Export_Format = "VBA" And UCase(STRCLIENT_CODE) <> "JPFARLEY" Then
If flgClient_Export_Format = "VBA" And UCase(STRCLIENT_CODE) <> "JPFARLEY" And UCase(STRCLIENT_CODE) <> "PERFORMANCEHEALTH" And UCase(STRCLIENT_CODE) <> "PARAGON" Then
'when we have all 3 addresses
            SQL = "INSERT INTO BLIerror (in_file,client_code,err_type,claim_num,facility,lname,fname," & _
            "addr1,addr2,city,state,zip,FA_addr1,FA_addr2,FA_city,FA_state,FA_zip,tin,bli_error,ppo,eff_date,trm_date, REF_D9, telephone, comments, PayTo_addr1,PayTo_addr2,PayTo_city,PayTo_state,PayTo_zip) " & _
            "Select '" & inputFile & "','" & STRCLIENT_CODE & "','Unconfirmed_Addr',i.claimid,i.[BillingOrgName],i.[renderinglastname],i.[renderingfirstname]," & _
            "left(i.[ZP4_BillingAddress1],50),left(isnull(i.[ZP4_BillingAddress2],space(0)),50),i.ZP4_Billingcity,i.ZP4_Billingstate,left(i.ZP4_Billingzip,5), " & _
            "left(i.[ZP4_LocationAddress1],50),left(isnull(i.[ZP4_LocationAddress2],space(0)),50),i.ZP4_Locationcity,i.ZP4_Locationstate,i.ZP4_Locationzip,i.[taxid],i.joined_key_encrypted,'','','', '', '', " & _
            "i.comments, " & _
            "left(i.ZP4_PayToAddress1,50), left(i.ZP4_PayToAddress2,50), i.ZP4_PayToCity, i.ZP4_PayToState, i.ZP4_PayToZip " & _
            "FROM " & STRCLIENT_CODE & ".dbo.inbound_edi_providers_shl i " & _
            "where len(i.comments) > 1 "

            x = ExecuteSQL2(SQL, spErr, sqlRow)
            'Stop
            'Stop
'when we have all 3 addresses
'            SQL = "INSERT INTO BLIerror (in_file,client_code,err_type,claim_num,facility,lname,fname," & _
'            "addr1,addr2,city,state,zip,FA_addr1,FA_addr2,FA_city,FA_state,FA_zip,tin,bli_error,ppo,eff_date,trm_date, REF_D9, telephone, comments, PayTo_addr1,PayTo_addr2,PayTo_city,PayTo_state,PayTo_zip) " & _
'            "Select '" & inputFile & "','" & STRCLIENT_CODE & "','Unconfirmed_Addr',i.claimid,i.[BillingOrgName],i.[renderinglastname],i.[renderingfirstname]," & _
'            "left(i.[ZP4_BillingAddress1],50),left(isnull(i.[ZP4_BillingAddress2],space(0)),50),i.ZP4_Billingcity,i.ZP4_Billingstate,left(i.ZP4_Billingzip,5), " & _
'            "left(i.[ZP4_LocationAddress1],50),left(isnull(i.[ZP4_LocationAddress2],space(0)),50),i.ZP4_Locationcity,i.ZP4_Locationstate,i.ZP4_Locationzip,i.[taxid],i.joined_key_encrypted,'','','', '', '', " & _
'            "'The address could not be verified.', " & _
'            "left(i.ZP4_PayToAddress1,50), left(i.ZP4_PayToAddress2,50), i.ZP4_PayToCity, i.ZP4_PayToState, i.ZP4_PayToZip " & _
'            "FROM " & STRCLIENT_CODE & ".dbo.inbound_edi_providers_shl i " & _
'            "where (i.[ZP4_BillingDPVConfirm] is null OR LTRIM(RTRIM(i.[ZP4_BillingDPVConfirm])) = '' or i.[ZP4_BillingDPVConfirm] not in('D','S','Y') " & _
'            "or i.[ZP4_PayToDPVConfirm] is null OR LTRIM(RTRIM(i.[ZP4_PayToDPVConfirm])) = '' or i.[ZP4_PayToDPVConfirm] not in('D','S','Y') " & _
'            "or i.[ZP4_LocationDPVConfirm] is null OR LTRIM(RTRIM(i.[ZP4_LocationDPVConfirm])) = '' or i.[ZP4_LocationDPVConfirm] not in('D','S','Y')) " & _
'            "and len(ltrim(rtrim(i.[ZP4_BillingAddress1]))) > 1 and len(ltrim(rtrim(i.[ZP4_LocationAddress1]))) > 1 and len(ltrim(rtrim(i.ZP4_PayToAddress1))) > 1"


'when we have Billing and PayTo
'            SQL = "INSERT INTO BLIerror (in_file,client_code,err_type,claim_num,facility,lname,fname," & _
'            "addr1,addr2,city,state,zip,FA_addr1,FA_addr2,FA_city,FA_state,FA_zip,tin,bli_error,ppo,eff_date,trm_date, REF_D9, telephone, comments, PayTo_addr1,PayTo_addr2,PayTo_city,PayTo_state,PayTo_zip) " & _
'            "Select '" & inputFile & "','" & STRCLIENT_CODE & "','Unconfirmed_Addr',i.claimid,i.[BillingOrgName],i.[renderinglastname],i.[renderingfirstname]," & _
'            "left(i.[ZP4_BillingAddress1],50),left(isnull(i.[ZP4_BillingAddress2],space(0)),50),i.ZP4_Billingcity,i.ZP4_Billingstate,left(i.ZP4_Billingzip,5), " & _
'            "left(i.[ZP4_LocationAddress1],50),left(isnull(i.[ZP4_LocationAddress2],space(0)),50),i.ZP4_Locationcity,i.ZP4_Locationstate,i.ZP4_Locationzip,i.[taxid],i.joined_key_encrypted,'','','', '', '', " & _
'            "'The address could not be verified.', " & _
'            "left(i.ZP4_PayToAddress1,50), left(i.ZP4_PayToAddress2,50), i.ZP4_PayToCity, i.ZP4_PayToState, i.ZP4_PayToZip " & _
'            "FROM " & STRCLIENT_CODE & ".dbo.inbound_edi_providers_shl i " & _
'            "where (i.[ZP4_BillingDPVConfirm] is null OR LTRIM(RTRIM(i.[ZP4_BillingDPVConfirm])) = '' or i.[ZP4_BillingDPVConfirm] not in('D','S','Y') " & _
'            "or i.[ZP4_PayToDPVConfirm] is null OR LTRIM(RTRIM(i.[ZP4_PayToDPVConfirm])) = '' or i.[ZP4_PayToDPVConfirm] not in('D','S','Y') " & _
'            ") " & _
'            "and len(ltrim(rtrim(i.[ZP4_BillingAddress1]))) > 1 and len(ltrim(rtrim(i.ZP4_PayToAddress1))) > 1"

'when we have Billing and Location


'20180417 - this wont work, b/c if we dont have an address, then it will populate when it shouldnt
'so we should build our string to execute then execute
'strQueryToExecute = strQueryToExecute + "INSERT INTO BLIerror (in_file,client_code,err_type,claim_num,facility,lname,fname, "
'strQueryToExecute = strQueryToExecute + "addr1,addr2,city,state,zip,FA_addr1,FA_addr2,FA_city,FA_state,FA_zip,tin,bli_error,ppo,eff_date,trm_date, REF_D9, telephone, comments, PayTo_addr1,PayTo_addr2,PayTo_city,PayTo_state,PayTo_zip) "
'strQueryToExecute = strQueryToExecute + "Select '" & inputFile & "','" & STRCLIENT_CODE & "','Unconfirmed_Addr',i.claimid,i.[BillingOrgName],i.[renderinglastname],i.[renderingfirstname], "
'strQueryToExecute = strQueryToExecute + "left(i.[ZP4_BillingAddress1],50),left(isnull(i.[ZP4_BillingAddress2],space(0)),50),i.ZP4_Billingcity,i.ZP4_Billingstate,left(i.ZP4_Billingzip,5), "
'strQueryToExecute = strQueryToExecute + "left(i.[ZP4_LocationAddress1],50),left(isnull(i.[ZP4_LocationAddress2],space(0)),50),i.ZP4_Locationcity,i.ZP4_Locationstate,i.ZP4_Locationzip,i.[taxid],i.joined_key_encrypted,'','','', '', '', "
'strQueryToExecute = strQueryToExecute + "'The address could not be verified.', "
'strQueryToExecute = strQueryToExecute + "left(i.ZP4_PayToAddress1,50), left(i.ZP4_PayToAddress2,50), i.ZP4_PayToCity, i.ZP4_PayToState, i.ZP4_PayToZip "
'strQueryToExecute = strQueryToExecute + "FROM " & STRCLIENT_CODE & ".dbo.inbound_edi_providers_shl i "

Else
'20200601 - changed the end to get distinct REF_D9
            SQL = "INSERT INTO BLIerror (in_file,client_code,err_type,claim_num,facility,lname,fname," & _
            "addr1,addr2,city,state,zip,[zip4],FA_addr1,FA_addr2,FA_city,FA_state,FA_zip,tin,bli_error,ppo,eff_date,trm_date, REF_D9, telephone, comments) " & _
            "Select '" & inputFile & "','" & STRCLIENT_CODE & "','Unconfirmed_Addr',i.claim_num,i.[85_last_org],i.[82_last_org],i.[82_first]," & _
            "i.[zp4_addr1],isnull(i.[zp4_addr2],space(0)),i.zp4_city,i.zp4_state,i.zp4_zip,i.zp4_zip4,i.[zp4_addr1_fa],isnull(i.[zp4_leftovers_fa],space(0)),i.zp4_city_fa,i.zp4_state_fa,i.zp4_zip_fa,i.[85_ssn_tin],i.bli_id,left(i.ppo_code,10),i.effective_date,i.termination_date, i.REF_D9, i.tel_number, " & _
            "i.err_type " & _
            "FROM " & STRCLIENT_CODE & ".dbo.inbound_edi_providers i " & _
            "where i.[err_resolution] = '90'  and i.ref_d9 in (select (ref_d9) from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers group by REF_D9) and [82_type] <> 'DUP' "
            x = ExecuteSQL2(SQL, spErr, sqlRow)
            
            SQL = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
            "set   [err_resolution] = '' " & _
            "where [err_resolution] = '90' "
            x = ExecuteSQL2(SQL, spErr, sqlRow)
            
End If
        ' UZP4_DPVConfirm = "D" Or UZP4_DPVConfirm = "S" Or UZP4_DPVConfirm = "N" Or UZP4_DPVConfirm = "Y"
'        rsTinDontMatch.MoveNext
'    Wend
'    End If
'    rsTinDontMatch.Close

'FindDataErrors_Exit:
    Screen.MousePointer = vbDefault
    Exit Function

'FindDataErrors_Error:
'    x = Error_Message("Finding Data Errors Failed")
'    GoTo FindDataErrors_Exit
End Function

Function Repopulate_Inbound_or_Set_Secondary()
        
        '20150701 - orig
        mainQry = "Select count(BLI_Key) FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
            "Where Err_resolution = 3"
        x = ExecuteSQL(mainQry, rscol, rsmodal)
        '20150701 - need a check here to see if we have a TIN with last 4 <> repeating character
        'and the error is 4 as well.
        'mainQry = "Select count(BLI_Key) FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
            "Where (Err_resolution = 3) or " & _
            "((right([85_ssn_tin],4)<>'0000' OR right([85_ssn_tin],5)<>'1111' OR right([85_ssn_tin],5)<>'2222' OR " & _
        "right([85_ssn_tin],5)<>'3333' OR right([85_ssn_tin],5)<>'4444' OR right([85_ssn_tin],5)<>'5555' OR " & _
        "right([85_ssn_tin],5)<>'6666' OR right([85_ssn_tin],5)<>'7777' OR right([85_ssn_tin],5)<>'8888' OR " & _
        "right([85_ssn_tin],5)<>'9999') and (Err_resolution = 4) and (upper(Err_Type) like '%TIN%')) "
        'x = ExecuteSQL(mainQry, rscol, rsmodal)
        
        
        
        
        'Select @SQL = 'UPDATE '+ @DBName + '.dbo.Secondary_EDI_Providers SET err_type=isnull(err_type,space(0)) + ''Tin'', err_resolution=2
        'WHERE (len([85_ssn_tin])<>9 OR [85_ssn_tin] is null OR
        'patindex(''%[^0-9]%'',[85_ssn_tin])>0 OR
        'left([85_ssn_tin],5)=''00000'' OR left([85_ssn_tin],5)=''11111'' OR left([85_ssn_tin],5)=''22222'' OR
        'left([85_ssn_tin],5)=''33333'' OR left([85_ssn_tin],5)=''44444'' OR left([85_ssn_tin],5)=''55555'' OR
        'left([85_ssn_tin],5)=''66666'' OR left([85_ssn_tin],5)=''77777'' OR left([85_ssn_tin],5)=''88888'' OR
        'left([85_ssn_tin],5)=''99999'')
        'AND [85_ssn_tin] <> ''000000100''
        
        If Trim(rscol(0, 0)) > 0 Or flgRecreateErrors = "Y" Or flgFaRecreateErrors = "Y" Then
        'if trim(rscol(0, 0)) > 0 then

Call Screen_Catch_up3

'*******************2007*********************************

            ' PSE006
If flgIRoute = "Y" Then
    mainQry = "TRUNCATE TABLE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    'If Len(spErr) > 0 Then GoTo SP_SQL_Error

    mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "([Sub_Entity_Code],[Sub_Type],[Sub_Name],[Sub_ID_Code_Qual],[Sub_ID_Code],[Sub_Entity_Code40]," & _
    "[Sub_Type40],[Sub_Name40],[Sub_ID_Code_Qual40],[Sub_ID_Code40],[Tel_Number],[Fax_Number],[85_Entity_ID_Code],[85_Type],[85_Last_org],[85_First],[85_Middle]," & _
    "[85_Prefix],[85_Suffix],[85_ID_Code_Qual],[85_SSN_TIN],[85_Addr1],[85_Addr2],[85_City],[85_State],[85_Zip],[85_Country],[BLI_ID],[Claim_Num],[82_Entity_ID_Code]," & _
    "[82_Type],[82_Last_org],[82_First],[82_Middle],[82_Prefix],[82_Suffix],[PRV_Degree],[Spec_Code],[Medicare_Number],[Medicaid_Number],[UPIN_Number],[Effective_Date],[Termination_Date],[PPO_Code],[FA_Entity_ID_Code],[FA_Type],[FA_Last_Org],[FA_Addr1],[FA_Addr2],[FA_City],[FA_State],[FA_Zip],[FA_Country],[Pos]," & _
    "[ZP4_Addr1],[ZP4_City],[ZP4_State],[ZP4_Zip],[ZP4_Zip4],[ZP4_County],[ZP4_leftovers],[ZP4_DPVConfirm],[ZP4_Addr2],[ZP4_Errors],[BLI_Key],[ZP4_Addr1_FA],[ZP4_City_FA],[ZP4_State_FA],[ZP4_Zip_FA],[ZP4_Zip4_FA],[ZP4_County_FA],[ZP4_leftovers_FA],[ZP4_DPVConfirm_FA],[ZP4_Errors_FA],[Client_Code],[In_File],[Net_Pay],[Discount]," & _
    "[HCP13Segment],[CheckExternal],err_type,err_resolution,bli_last_org,HCP01,Service_From,Service_To,PPO_Plan,NetChoice,RefF8,No_Loc, RefEI, REFSY,NPI,[82_NPI], REF_D9) " & _
    "SELECT [Sub_Entity_Code],[Sub_Type],[Sub_Name],[Sub_ID_Code_Qual],[Sub_ID_Code],[Sub_Entity_Code40]," & _
    "[Sub_Type40],[Sub_Name40],[Sub_ID_Code_Qual40],[Sub_ID_Code40],[Tel_Number],[Fax_Number],[85_Entity_ID_Code],[85_Type],[85_Last_org],[85_First],[85_Middle]," & _
    "[85_Prefix],[85_Suffix],[85_ID_Code_Qual],[85_SSN_TIN],[85_Addr1],[85_Addr2],[85_City],[85_State],[85_Zip],[85_Country],[BLI_ID],[Claim_Num],[82_Entity_ID_Code]," & _
    "[82_Type],[82_Last_org],[82_First],[82_Middle],[82_Prefix],[82_Suffix],[PRV_Degree],[Spec_Code],[Medicare_Number],[Medicaid_Number],[UPIN_Number],[Effective_Date],[Termination_Date],[PPO_Code],[FA_Entity_ID_Code],[FA_Type],[FA_Last_Org],[FA_Addr1],[FA_Addr2],[FA_City],[FA_State],[FA_Zip],[FA_Country],[Pos]," & _
    "[ZP4_Addr1],[ZP4_City],[ZP4_State],[ZP4_Zip],[ZP4_Zip4],[ZP4_County],[ZP4_leftovers],[ZP4_DPVConfirm],[ZP4_Addr2],[ZP4_Errors],[BLI_Key],[ZP4_Addr1_FA],[ZP4_City_FA],[ZP4_State_FA],[ZP4_Zip_FA],[ZP4_Zip4_FA],[ZP4_County_FA],[ZP4_leftovers_FA],[ZP4_DPVConfirm_FA],[ZP4_Errors_FA],[Client_Code],[In_File],[Net_Pay],[Discount]," & _
    "[HCP13Segment],[CheckExternal],err_type,err_resolution,bli_last_org,HCP01,Service_From,Service_To,PPO_Plan,NetChoice,RefF8,No_Loc, RefEI, REFSY,NPI,[82_NPI], REF_D9 FROM ##reprocess " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    'If Len(spErr) > 0 Then GoTo SP_SQL_Error

    mainQry = "DROP TABLE ##reprocess"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    
    '20150707 - but if we didnt have a ##reprocess table, we need to handle that
    If spErr Like "*Cannot drop*" Then spErr = ""
    '20150707 - end
    
    'If Len(spErr) > 0 Then GoTo SP_SQL_Error
End If
            '
            'GoTo Re_Process
            flgGOTO = "Re_Process"
'20120917 - added logic for Re_Process

'20130613 - added from KYH (will need this at the other Re_Process as well
Call Dup_Office_Name_Logic
'20130613 - end

Re_Process:
        Screen.MousePointer = vbHourglass

'20130613 - added from KYH (will need this at the other Re_Process as well
Call Dup_Logic
'20130613 - end

'20150130
Call Place_of_Service_Lookup_inbound

'20140624 - ACS external lookups
'20140107 - we are not going to do this again, we already did it, and causes HUGE delays
'Call ACS_External_Lookups
'20140624 - end ACS external lookups

Call CreateBLI
'If Len(spErr) > 0 Then GoTo SP_SQL_Error

Call frmMain_Step_5_Done

Call Address_update_where_Same

Call Iroute_logic_inbound_into_reprocess

Call Inbound_PPO_Update_Original_PPO_to_PPO

Call Unmatched_Plan_Check

Call Iroute_Logic

'20140310 - we were missing this call to populate_specs_from_external
Call Populate_Specs_From_External

Call PopulateSecondary

'20220225 - comments inside say to do it before secondary is populated, but it doesnt matter, inbound is saved.
'20220321 - lets make it in an IF statement
If flgUseSurehitViewer = "Y" Then
    Update_BLI_Providers_Tracking_2
End If
'20220225 - end

'20130515 - Gerard says we dont need to call the PPO_by_Tin table anymore, claims look normal
'Call PPO_By_Tin_Updating

Call Secondary_prv_match

Call Secondary_insert_Dup_PPO

'If Len(spErr) > 0 Then GoTo SP_SQL_Error

Call frmMain_Step_6_Done

Call Secondary_Iroute_Logic
'Iroute not tested - n/a for cyp053

'20131218 - for PSE
Call PPO_Routing_PSE
'20131218

'Call BOG_lookup


Call Screen_catch_up2

Call FindDataErrors
'20210517
'20120917 - end re_process logic
        Else
            '20150701 - orig
            'strQuery = "UPDATE i SET i.BLI_ID= " & _
            "CASE Left(i.bli_id,1) WHEN 'I' THEN " & _
            "'IBLIerror' + cast(i.BLI_Key as varchar) + rtrim(left(s.err_type,5)) " & _
            "ELSE 'BLIerror' + cast(i.BLI_Key as varchar) + rtrim(left(s.err_type,5)) END " & _
            "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers i JOIN " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers s ON " & _
            "i.BLI_ID=s.BLI_ID AND i.PPO_Code=s.Original_PPO AND i.Effective_Date=s.Effective_Date AND i.Termination_Date=s.Termination_Date " & _
            "WHERE s.Err_resolution IN(2,4)"
            '20150701 - need to account for TIN
            strQuery = "UPDATE i SET i.BLI_ID= " & _
            "CASE Left(i.bli_id,1) WHEN 'I' THEN " & _
            "'IBLIerror' + cast(i.BLI_Key as varchar) + rtrim(left(s.err_type,5)) " & _
            "ELSE 'BLIerror' + cast(i.BLI_Key as varchar) + rtrim(left(s.err_type,5)) END " & _
            "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers i JOIN " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers s ON " & _
            "i.BLI_ID=s.BLI_ID and i.[85_ssn_tin]=s.[85_ssn_tin] AND i.PPO_Code=s.Original_PPO AND i.Effective_Date=s.Effective_Date AND i.Termination_Date=s.Termination_Date " & _
            "WHERE s.Err_resolution IN(2,4)"
            x = ExecuteSQL2(strQuery, spErr, sqlRow)
            
          '20170920
          If UCase(STRCLIENT_CODE) = "UNIFIEDLIFE" Then
              SQL = "Update s " & _
              "set s.BLI_ID = i.BLI_ID " & _
              "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers_snapshot s join " & STRCLIENT_CODE & ".dbo.inbound_edi_providers i on s.pos = i.pos " & _
              "  "
          x = ExecuteSQL2(SQL, spErr, sqlRow)
          
          '20171002 - we need to record our errors in the report for UnifiedLife rather than blanking them out
            SQL = "INSERT INTO BLIerror (in_file,client_code,err_type,claim_num,facility,lname,fname," & _
            "addr1,addr2,city,state,zip,[zip4],FA_addr1,FA_addr2,FA_city,FA_state,FA_zip,tin,bli_error,ppo,eff_date,trm_date, REF_D9, telephone) " & _
            "Select '" & inputFile & "','" & STRCLIENT_CODE & "',i.err_type,i.claim_num,i.[85_last_org],i.[82_last_org],i.[82_first]," & _
            "i.[zp4_addr1],isnull(i.[zp4_addr2],space(0)),i.zp4_city,i.zp4_state,i.zp4_zip,i.zp4_zip4,i.[zp4_addr1_fa],isnull(i.[zp4_leftovers_fa],space(0)),i.zp4_city_fa,i.zp4_state_fa,i.zp4_zip_fa,i.[85_ssn_tin],i.bli_id,i.ppo_code,i.effective_date,i.termination_date, i.REF_D9, i.tel_number " & _
            "FROM " & STRCLIENT_CODE & ".dbo.inbound_edi_providers i " & _
            "WHERE i.bli_id LIKE '%BLIerr%'"
            x = ExecuteSQL2(SQL, spErr, sqlRow)
          '20171002 - end
          
            SQL = "Update s " & _
                "set s.rendering_key = '', " & _
                "s.location_key = '', " & _
                "s.final_key = '' " & _
                "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers_snapshot s " & _
                "where s.bli_id LIKE '%BLIerr%'  "
            x = ExecuteSQL2(SQL, spErr, sqlRow)
          End If
          '20170920
          
          
            'If Len(spErr) > 0 Then GoTo SP_SQL_Error

'20150701 we need to make a call to truncate secondary, and repopulate with the new bli_id's
'if we have a tin that is not repeating that has an error.
''20210517 - comment out
''20210517 - why are we doing this for a "bad tin record, its still not going to create the right key, just switch the addresses in the key
''if search for "Err_resolution = 4" we will see it was commented out in another spot already.
'        mainQry = "Select count(BLI_Key) FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
'            "Where " & _
'            "((right([85_ssn_tin],4)<>'0000' and right([85_ssn_tin],4)<>'1111' and right([85_ssn_tin],4)<>'2222' and " & _
'        "right([85_ssn_tin],4)<>'3333' and right([85_ssn_tin],4)<>'4444' and right([85_ssn_tin],4)<>'5555' and " & _
'        "right([85_ssn_tin],4)<>'6666' and right([85_ssn_tin],4)<>'7777' and right([85_ssn_tin],4)<>'8888' and " & _
'        "right([85_ssn_tin],4)<>'9999') and (Err_resolution = 4) and (upper(Err_Type) like '%TIN%')) "
'        x = ExecuteSQL(mainQry, rscol, rsmodal)
'        If (Trim(rscol(0, 0)) > 0) And (flgClientBilling = "3" Or flgClientBilling = "2" Or flgClientBilling = "1" Or flgClientBilling = "4") Then
'            strQuery = "truncate table " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers "
'            x = ExecuteSQL2(strQuery, spErr, sqlRow)
'            'recreate inbound key
'            iret = ExecuteSP("New_BLIKey_Facility" & "'" & strDB & "'", spErr)
'            iret = ExecuteSP("Create_New_BLIKey_Loc" & "'" & strDB & "'", spErr)
'
'            strQuery = "UPDATE i SET i.BLI_ID= " & _
'                "CASE Left(i.bli_id,1) WHEN 'I' THEN " & _
'                "'IBLIerror' + cast(i.BLI_Key as varchar) + rtrim(left(i.err_type,5)) " & _
'                "ELSE 'BLIerror' + cast(i.BLI_Key as varchar) + rtrim(left(i.err_type,5)) END " & _
'                "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers i WHERE i.Err_resolution IN(2,4)"
'                x = ExecuteSQL2(strQuery, spErr, sqlRow)
'
'            'populate secondary
'            Call PopulateSecondary
'            Call Secondary_prv_match
'            Call Secondary_insert_Dup_PPO
'            Call frmMain_Step_6_Done
'            Call Secondary_Iroute_Logic
'            Call PPO_Routing_PSE
'            Call Screen_catch_up2
'            'Call FindDataErrors
'
'        End If
'        '20150701 - end
''20210517 - end comment out

            strQuery = "UPDATE " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers SET BLI_ID= " & _
            "CASE Left(bli_id,1) WHEN 'I' THEN " & _
            "'IBLIerror' + cast(BLI_Key as varchar) + rtrim(left(err_type,5)) " & _
            "ELSE 'BLIerror' + cast(BLI_Key as varchar) + rtrim(left(err_type,5)) END, Err_resolution=4 " & _
            "WHERE Err_resolution IN(2,4)"
            x = ExecuteSQL2(strQuery, spErr, sqlRow)


If flgIRoute = "Y" Then
    'mainQry = "DROP TABLE ##reprocess"
    mainQry = "if exists (select * from tempdb..sysobjects where name = '##ReProcess') drop table ##ReProcess"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    'If Len(spErr) > 0 Then GoTo SP_SQL_Error
End If

        End If

End Function
Function Client_Special_Error()




'20160614 20160603
    SQL = "Update s SET err_resolution = '99' " & _
            "FROM " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers s JOIN " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers i ON " & _
            "s.BLI_key=i.BLI_key " & _
            "WHERE i.Err_resolution IN(99)"
    x = ExecuteSQL2(SQL, spErr, sqlRow)
    
'    SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET err_type = 'REQ' " & _
'          "WHERE err_resolution = '99' "
'    x = ExecuteSQL2(SQL, spErr, sqlRow)
    
    SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers SET err_type = 'REQ' " & _
          "WHERE err_resolution = '99' "
    x = ExecuteSQL2(SQL, spErr, sqlRow)

'Now we need to assign the key
'20160623 - taking out "and i.bli_key = s.bli_key" in the from b/c it could have duped out.
'20160711 - adding it in again b/c we are copying over all errors

        strQuery = "UPDATE i SET i.BLI_ID= " & _
            "CASE Left(i.bli_id,1) WHEN 'I' THEN " & _
            "'IBLIerror' + cast(i.BLI_Key as varchar) + rtrim(left(i.err_type,5)) " & _
            "ELSE 'BLIerror' + cast(i.BLI_Key as varchar) + rtrim(left(i.err_type,5)) END " & _
            "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers i " & _
            "WHERE i.Err_resolution IN(99)"
        x = ExecuteSQL2(strQuery, spErr, sqlRow)

'20160711 - lets make sure we have our REQ errors in Secondary so it will make the error report
'20160614 20160603
'lets copy our errors too
SQL = "Insert INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers " & _
      "Select * from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a Where a.err_resolution = '99' and " & _
      "a.bli_key not in (select bli_key from " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers) "
Y = ExecuteSQL2(SQL, spErr, sqlRow)

'lets copy our errors too
'SQL = "Insert INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers " & _
      "Select * from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a Where a.BLI_Key = (Select max(BLI_Key) from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers  b where a.BLI_ID = b.BLI_ID and  a.PPO_Code=b.PPO_Code " & _
      "and a.Effective_Date= b.Effective_Date and a.Termination_Date=b.Termination_Date and a.err_type = b.err_type and a.err_resolution = '99' group by BLI_ID, PPO_Code, Effective_Date, Termination_Date, err_type, err_resolution)"
'Y = ExecuteSQL2(SQL, spErr, sqlRow)
'Stop
'20160614 20160603
'20160711

'20160711 - this isnt working the way we'd like, so commenting out.
'        strQuery = "UPDATE i SET i.BLI_ID= " & _
            "CASE Left(i.bli_id,1) WHEN 'I' THEN " & _
            "'IBLIerror' + cast(i.BLI_Key as varchar) + rtrim(left(s.err_type,5)) " & _
            "ELSE 'BLIerror' + cast(i.BLI_Key as varchar) + rtrim(left(s.err_type,5)) END " & _
            "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers i JOIN " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers s ON " & _
            "i.BLI_ID=s.BLI_ID and i.[85_ssn_tin]=s.[85_ssn_tin] AND i.PPO_Code=s.Original_PPO AND i.Effective_Date=s.Effective_Date AND i.Termination_Date=s.Termination_Date " & _
            "WHERE s.Err_resolution IN(99)"
'        x = ExecuteSQL2(strQuery, spErr, sqlRow)
        
        strQuery = "UPDATE " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers SET BLI_ID= " & _
            "CASE Left(bli_id,1) WHEN 'I' THEN " & _
            "'IBLIerror' + cast(BLI_Key as varchar) + rtrim(left(err_type,5)) " & _
            "ELSE 'BLIerror' + cast(BLI_Key as varchar) + rtrim(left(err_type,5)) END, Err_resolution=4 " & _
            "WHERE Err_resolution IN(99)"
        x = ExecuteSQL2(strQuery, spErr, sqlRow)
'Now we need to assign those errors to the inbound table
'20160614 20160603 end

'20240828 - re-activating this code below.  We have UnifiedLife that this comes in handy for.
'20160601 - we will be hitting the Client_Special_Error table here
Dim rsSpecialError As New ADODB.Recordset

SQL = "SELECT client, isnull(field1,space(0)), isnull(value1,space(0)), isnull(field2,space(0)), isnull(value2,space(0)), " & _
        "isnull(field3,space(0)), isnull(value3,space(0)),isnull(field4,space(0)), isnull(value4,space(0)), isnull(field5,space(0)), isnull(value5,space(0)), criteria " & _
        "FROM Client_Special_Error WHERE client='" & STRCLIENT_CODE & "'"


    rsSpecialError.Open SQL, shConn, adOpenStatic, adLockOptimistic
    While Not rsSpecialError.EOF

    SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers SET " & rsSpecialError(1) & "='" & rsSpecialError(2) & " ' "

            If Len(rsSpecialError(3)) > 0 Then
                SQL = SQL & ", " & rsSpecialError(3) & "='" & rsSpecialError(4) & " ' "
            End If
            If Len(rsSpecialError(5)) > 0 Then
                SQL = SQL & ", " & rsSpecialError(5) & "='" & rsSpecialError(6) & " ' "
            End If
            If Len(rsSpecialError(7)) > 0 Then
                SQL = SQL & ", " & rsSpecialError(7) & "='" & rsSpecialError(8) & " ' "
            End If
            If Len(rsSpecialError(9)) > 0 Then
                SQL = SQL & ", " & rsSpecialError(9) & "='" & rsSpecialError(10) & " ' "
            End If
        SQL = SQL & "WHERE " & rsSpecialError(11)
        x = ExecuteSQL2(SQL, spErr, sqlRow)

        rsSpecialError.MoveNext
    Wend

    rsSpecialError.Close
'20160601 - end Client_Special_Error

'Now we need to assign the key
        strQuery = "UPDATE i SET i.BLI_ID= " & _
            "CASE Left(i.bli_id,1) WHEN 'I' THEN " & _
            "'IBLIerror' + cast(i.BLI_Key as varchar) + rtrim(left(s.err_type,5)) " & _
            "ELSE 'BLIerror' + cast(i.BLI_Key as varchar) + rtrim(left(s.err_type,5)) END " & _
            "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers i JOIN " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers s ON " & _
            "i.BLI_ID=s.BLI_ID and i.[85_ssn_tin]=s.[85_ssn_tin] AND i.PPO_Code=s.Original_PPO AND i.Effective_Date=s.Effective_Date AND i.Termination_Date=s.Termination_Date " & _
            "WHERE s.Err_resolution IN(99)"
        x = ExecuteSQL2(strQuery, spErr, sqlRow)

        strQuery = "UPDATE " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers SET BLI_ID= " & _
            "CASE Left(bli_id,1) WHEN 'I' THEN " & _
            "'IBLIerror' + cast(BLI_Key as varchar) + rtrim(left(err_type,5)) " & _
            "ELSE 'BLIerror' + cast(BLI_Key as varchar) + rtrim(left(err_type,5)) END, Err_resolution=4 " & _
            "WHERE Err_resolution IN(99)"
        x = ExecuteSQL2(strQuery, spErr, sqlRow)
'Now we need to assign those errors to the inbound table
'20240828 - end re-activating

End Function  '20160614
Function Client_Special_Error_Import()
'20160614 20160601 - we will be hitting the Client_Special_Error table here
Dim rsSpecialError As New ADODB.Recordset

SQL = "SELECT client, isnull(field1,space(0)), isnull(value1,space(0)), isnull(field2,space(0)), isnull(value2,space(0)), " & _
        "isnull(field3,space(0)), isnull(value3,space(0)),isnull(field4,space(0)), isnull(value4,space(0)), isnull(field5,space(0)), isnull(value5,space(0)), criteria " & _
        "FROM Client_Special_Error_import WHERE client='" & STRCLIENT_CODE & "'"


    rsSpecialError.Open SQL, shConn, adOpenStatic, adLockOptimistic
    While Not rsSpecialError.EOF
    
    'If Mid(rsSpecialError(11), 1, Len(rsSpecialError(11)) - 1) Then
    'If " & rsSpecialError(11) & " Then
    If Left(str85_Zip, 5) = "21117" And str85_Addr1 Like "*10455*" Then
        flgMarkItBad = "Y"
    End If
    SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers SET " & rsSpecialError(1) & "='" & rsSpecialError(2) & " ' "

   '20160614 20160601 - going to leave this in here, incase we need to use these columns for specific errors later.
   ' SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET " & rsSpecialError(1) & "='" & rsSpecialError(2) & " ' "
            If Len(rsSpecialError(3)) > 0 Then
                SQL = SQL & ", " & rsSpecialError(3) & "='" & rsSpecialError(4) & " ' "
            End If
            If Len(rsSpecialError(5)) > 0 Then
                SQL = SQL & ", " & rsSpecialError(5) & "='" & rsSpecialError(6) & " ' "
            End If
            If Len(rsSpecialError(7)) > 0 Then
                SQL = SQL & ", " & rsSpecialError(7) & "='" & rsSpecialError(8) & " ' "
            End If
            If Len(rsSpecialError(9)) > 0 Then
                SQL = SQL & ", " & rsSpecialError(9) & "='" & rsSpecialError(10) & " ' "
            End If
        SQL = SQL & "WHERE " & rsSpecialError(11)
        x = ExecuteSQL2(SQL, spErr, sqlRow)
        
        rsSpecialError.MoveNext
    Wend
    
    rsSpecialError.Close
'20160614 20160601 - end Client_Special_Error

'Now we need to assign the key
        strQuery = "UPDATE i SET i.BLI_ID= " & _
            "CASE Left(i.bli_id,1) WHEN 'I' THEN " & _
            "'IBLIerror' + cast(i.BLI_Key as varchar) + rtrim(left(s.err_type,5)) " & _
            "ELSE 'BLIerror' + cast(i.BLI_Key as varchar) + rtrim(left(s.err_type,5)) END " & _
            "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers i JOIN " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers s ON " & _
            "i.BLI_ID=s.BLI_ID and i.[85_ssn_tin]=s.[85_ssn_tin] AND i.PPO_Code=s.Original_PPO AND i.Effective_Date=s.Effective_Date AND i.Termination_Date=s.Termination_Date " & _
            "WHERE s.Err_resolution IN(99)"
        x = ExecuteSQL2(strQuery, spErr, sqlRow)
        
        strQuery = "UPDATE " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers SET BLI_ID= " & _
            "CASE Left(bli_id,1) WHEN 'I' THEN " & _
            "'IBLIerror' + cast(BLI_Key as varchar) + rtrim(left(err_type,5)) " & _
            "ELSE 'BLIerror' + cast(BLI_Key as varchar) + rtrim(left(err_type,5)) END, Err_resolution=4 " & _
            "WHERE Err_resolution IN(99)"
        x = ExecuteSQL2(strQuery, spErr, sqlRow)
'Now we need to assign those errors to the inbound table



End Function '20160614
Function Secondary_Blank_Bad_NPI()

shConn.Execute "UPDATE " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers SET NPI=space(0) WHERE (len(isnull(NPI,space(0)))<>10) or NPI = '0000000000' or NPI = '9999999999' "
    'If Len(spErr) > 0 Then GoTo SP_SQL_Error

End Function

Function Apply_82_NPI()

If flg85NPIflag = "Y" Or flg85NPIflag = "y" Then
Else
    '20130123 - would be better to use len isnull logic for 82 names, and ltrim/rtrim to be safe. Corrected
    '--20200925 - if we are setting the NPI to the 82_NPI here we already did our compare for setting the match_prv status, but maybe we check again.
    mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers SET NPI=[82_NPI] WHERE (len([82_NPI]) = 10) And   len(rtrim(ltrim(isnull([82_First],space(0)))))> 0 and len(ltrim(rtrim(isnull([82_last_org],space(0))))) > 0"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    'If Len(spErr) > 0 Then GoTo SP_SQL_Error

End If

End Function

Function Secondary_NPI_Out_Of_Range()

'20120326/20121011 - djs - now getting rid of NPI when we don't want it
If flgNPIexport = "N" Then
    mainQry = "update " & STRCLIENT_CODE & ".dbo.secondary_edi_providers set NPI=space(0), [82_NPI]=space(0)"
x = ExecuteSQL2(mainQry, spErr, sqlRow)
End If
'20120326/20121011 - end djs

'20140903 - going to blank out NPIs for ACS if out of range - more apples to apple comparison
If UCase(STRCLIENT_CODE) = "ACS158" Then
    mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers SET NPI=space(0) WHERE (NPI > '2999999999')"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
End If
'20140903 - end

    '20130515 - gerard sees nothing wrong with passing NPI as it was on the claim. Initial req by Benesys.
    'mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers SET NPI=space(0) WHERE (NPI > '2999999999')"
    'x = ExecuteSQL2(mainQry, spErr, sqlRow)
    'If Len(spErr) > 0 Then GoTo SP_SQL_Error

End Function

Function Insert_into_NPI_All()

    mainQry = "INSERT INTO NPI_All(NPI,TIN,BLI,baddr1,baddr2,bcity,bstate,bzip,bzip4,bcounty) " & _
        "SELECT NPI,[85_ssn_tin]," & _
    "CASE left(BLI_ID,1) when 'I' then STUFF(BLI_ID,1,1,left(right([85_ssn_tin],4),1)) else BLI_ID end,zp4_addr1,zp4_addr2,zp4_city,zp4_state,zp4_zip,zp4_zip4,zp4_county " & _
        "FROM " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers WHERE len(isnull(NPI,space(0)))=10 AND BLI_ID not like '%BLIerr%'"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    'If Len(spErr) > 0 Then GoTo SP_SQL_Error

    mainQry = "delete from NPI_All where ID not in(" & _
        "select max(ID) from NPI_all " & _
        "group by npi, bli)"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    'If Len(spErr) > 0 Then GoTo SP_SQL_Error

End Function

Function Check_for_unmatched_PPOs()
Check_for_unmatched_PPO:
mainQry = "SELECT Count(a.PPO_Code) from " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers a " & _
          "LEFT JOIN SUREHIT.dbo.PPO_Xref x ON a.PPO_Code = x.Inbound_PPO_Code AND a.Client_Code = x.Client_Code " & _
          "Where Len(a.PPO_Code) > 0 AND HCP01 <> '00' AND x.Inbound_PPO_Code IS NULL"

'mainQry = "Select count(a.PPO_Code) FROM " & STRCLIENT_CODE & ".dbo.secondary_EDI_Providers a LEFT OUTER JOIN PPO_Xref ON LTRIM(RTRIM(a.PPO_Code)) = PPO_Xref.Inbound_PPo_code " & _
'            "Where HCP01 <> '00' AND (NOT EXISTS (SELECT  b.Inbound_PPo_code, b.OutBound_PPO_code, b.BLI_PPo_Code, b.Client_code " & _
'            "FROM  dbo.PPO_Xref b WHERE a.PPO_Code = b.Inbound_PPo_code and b.Client_Code = a.Client_Code))"
        x = ExecuteSQL(mainQry, rscol, rsmodal)
        If Trim(rscol(0, 0)) <> 0 Then

            Screen.MousePointer = vbDefault
            'need to make unmatched PPO

'20120703 - creating temp table for unmatched PPO_Xref
mainQry = "Drop TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_unmatched_PPO_Xref] "
x = ExecuteSQL(mainQry, rscol, rsmodal)

mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_unmatched_PPO_Xref]( " & _
    "[Client_Code] [nvarchar](30) NULL, " & _
    "[Inbound_PPo_code] [nvarchar](50) NULL, " & _
    "[OutBound_PPo_code] [nvarchar](50) NULL, " & _
    "[BLI_PPo_code] [nvarchar](50) NULL, " & _
    "[Creation_Date] [datetime] NULL CONSTRAINT [DF_PPO_Xref_Creation_Date]  DEFAULT (getdate()), " & _
    "[OldOutBound_PPo_Code] [nvarchar](50) NULL, " & _
    "[ChangeDate] [datetime] NULL, " & _
    "[CheckExternal] [nvarchar](50) NULL, " & _
    "[NoLoad] [bit] NULL CONSTRAINT [DF_PPO_Xref_NoLoad]  DEFAULT ((0)), " & _
    "[Spec_Code] [nvarchar](50) NULL, " & _
    "[Eff_Date] [varchar](8) NULL CONSTRAINT [DF_PPO_Xref_Eff_Date]  DEFAULT (space((0))), " & _
    "[Lookup_Type] [int] NULL CONSTRAINT [DF_PPO_Xref_Lookup_Type]  DEFAULT ((0)), " & _
    "[Orig_HCP04] [char](1) NULL CONSTRAINT [DF_PPO_Xref_Orig_HCP04]  DEFAULT ('N'), " & _
    "[Dup_PPO] [nvarchar](50) NULL CONSTRAINT [DF_PPO_Xref_Dup_PPO]  DEFAULT (NULL) ) "
 x = ExecuteSQL(mainQry, rscol, rsmodal)
 'end 20120703


    '20120720 - test to see if we have zero rows - if so, we are done here.
mainQry = "Select count(a.Inbound_PPO_Code) FROM " & STRCLIENT_CODE & ".[dbo].[Temp_unmatched_PPO_Xref] a "
        x = ExecuteSQL(mainQry, rscol, rsmodal)
        If Trim(rscol(0, 0)) <> 0 Then

            '20120719 - this gets called at the end - bombs
            frmPPO_sec.Show 1
            GoTo Check_for_unmatched_PPO

        End If
    'End If


            'If flgAbort <> "N" Then GoTo Aborted

        End If

'20140227 - orig:
'        mainQry = "Update a SET a.Effective_Date = b.Eff_Date from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a, PPO_Xref b " & _
'                  "WHERE a.Client_Code=b.Client_Code " & _
'                  "AND a.PPO_code=b.inbound_ppo_code " & _
'                  "AND len(b.Eff_Date)>0"
'
'        x = ExecuteSQL(mainQry, rscol, rsmodal)
'
'        mainQry = "Update a SET a.Effective_Date = b.Eff_Date from " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers a, PPO_Xref b " & _
'                  "WHERE a.Client_Code=b.Client_Code " & _
'                  "AND a.PPO_code=b.inbound_ppo_code " & _
'                  "AND len(b.Eff_Date)>0"
'
'        x = ExecuteSQL(mainQry, rscol, rsmodal)

'20150407 - causing issue with Benesys, so making an if statement, and using what is in current multiuser for them
If UCase(STRCLIENT_CODE) = "BENESYS" Then
        mainQry = "Update a SET a.Effective_Date = b.Eff_Date from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a, PPO_Xref b " & _
                  "WHERE a.Client_Code=b.Client_Code " & _
                  "AND a.PPO_code=b.inbound_ppo_code " & _
                  "AND (len(ltrim(rtrim(b.checkexternal))) = 0 or b.checkexternal is null) " & _
                  "AND len(b.Eff_Date)>0"

        x = ExecuteSQL(mainQry, rscol, rsmodal)

        mainQry = "Update a SET a.Effective_Date = b.Eff_Date from " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers a, PPO_Xref b " & _
                  "WHERE a.Client_Code=b.Client_Code " & _
                  "AND a.PPO_code=b.inbound_ppo_code " & _
                  "AND (len(ltrim(rtrim(b.checkexternal))) = 0 or b.checkexternal is null) " & _
                  "AND len(b.Eff_Date)>0"
                  
        x = ExecuteSQL(mainQry, rscol, rsmodal)
Else


'20140227 - new - added the bit about checkexternal is null,
'20140708 - added where we do not have an effective date already...
        mainQry = "Update a SET a.Effective_Date = b.Eff_Date from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a, PPO_Xref b " & _
                  "WHERE a.Client_Code=b.Client_Code " & _
                  "AND a.PPO_code=b.inbound_ppo_code " & _
                  "AND (len(ltrim(rtrim(b.checkexternal))) = 0 or b.checkexternal is null) " & _
                  "AND len(b.Eff_Date)>0 " & _
                  "AND len(ltrim(rtrim(a.Effective_Date))) <> 8 "

        x = ExecuteSQL(mainQry, rscol, rsmodal)

'20140708 - added where we do not have an effective date already...
        mainQry = "Update a SET a.Effective_Date = b.Eff_Date from " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers a, PPO_Xref b " & _
                  "WHERE a.Client_Code=b.Client_Code " & _
                  "AND a.PPO_code=b.inbound_ppo_code " & _
                  "AND (len(ltrim(rtrim(b.checkexternal))) = 0 or b.checkexternal is null) " & _
                  "AND len(b.Eff_Date)>0 " & _
                  "AND len(ltrim(rtrim(a.Effective_Date))) <> 8 "

        x = ExecuteSQL(mainQry, rscol, rsmodal)
End If 'end if is from 20150407, breaking out for Benesys
End Function
Function Update_Provider_Frequency()
Dim mainQry As String
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset

'Table_Provider_Frequency
'bli_id
'tin
'in_file
'in_file_frequency
'Stop

mainQry = "insert into " & STRCLIENT_CODE & ".dbo.table_provider_frequency ( " & _
"bli_id, tin, in_file, in_file_frequency ) " & _
"select bli_id, [85_ssn_tin], in_file, count(bli_id) as freq " & _
"From " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
"group by BLI_ID, [85_SSN_TIN], In_File " & _
" "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'Stop
'table_provider_frequency_total
'bli_id
'tin
'in_file_frequency
'first_file_date
'last_file_date
'Stop

If GOVTIN.State = adStateOpen Then GOVTIN.Close

mainQry = "select a.bli_id, count(a.bli_id) as freq from " & _
" " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
"  JOIN " & STRCLIENT_CODE & ".dbo.table_provider_frequency_total b ON a.bli_id = b.bli_id " & _
" group by a.bli_id " & _
"  " & _
"  "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
mainQry = "update " & STRCLIENT_CODE & ".dbo.table_provider_frequency_total " & _
"set in_file_frequency = '" & GOVTIN(1) & "' + " & STRCLIENT_CODE & ".dbo.table_provider_frequency_total.in_file_frequency , last_file_date = getdate()  " & _
"where " & STRCLIENT_CODE & ".dbo.table_provider_frequency_total.bli_id =  '" & GOVTIN(0) & "' " & _
" "

x = ExecuteSQL2(mainQry, spErr, sqlRow)

'Stop

GOVTIN.MoveNext
Wend

'Stop

mainQry = "insert into " & STRCLIENT_CODE & ".dbo.table_provider_frequency_total ( " & _
"bli_id, tin, in_file_frequency ) " & _
"select bli_id, [85_ssn_tin], count(bli_id) " & _
"From " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
"where bli_id not in (select distinct bli_id from " & STRCLIENT_CODE & ".dbo.table_provider_frequency_total) " & _
"group by BLI_ID, [85_SSN_TIN] " & _
" "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

End Function
Function Update_Chekka()

    mainQry = "UPDATE c SET c.match_date=s.match_date, c.match_file=s.match_file " & _
        "FROM " & STRCLIENT_CODE & ".dbo.chekka c JOIN " & STRCLIENT_CODE & ".dbo.secondary_edi_providers s ON " & _
        "c.bli_key=s.bli_key"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    'If Len(spErr) > 0 Then GoTo SP_SQL_Error

    mainQry = "UPDATE c SET c.outty='Previously Sent' " & _
        "FROM " & STRCLIENT_CODE & ".dbo.chekka c JOIN " & STRCLIENT_CODE & ".dbo.secondary_edi_providers s ON " & _
        "c.bli_key=s.bli_key WHERE isnull(s.match_net,0)<>1 AND s.checkexternal not like '%not_sent%'"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    'If Len(spErr) > 0 Then GoTo SP_SQL_Error

    mainQry = "UPDATE chekka SET outty=lookup_result, match_date=null, match_file=space(0) " & _
        "FROM " & STRCLIENT_CODE & ".dbo.chekka " & _
        "WHERE len(isnull(outty,space(0)))=0 AND (lookup_result LIKE '%exact%' OR lookup_result LIKE '%unknown%' OR lookup_result LIKE '%no loc%') AND seccy=1"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    'If Len(spErr) > 0 Then GoTo SP_SQL_Error

End Function



