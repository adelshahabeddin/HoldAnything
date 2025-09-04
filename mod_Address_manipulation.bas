Attribute VB_Name = "mod_Address_manipulation"
Function Populate_Bill_Street()

   Dim rscol, rsmodal
   Dim SQL As String
   Dim iret, x As Integer
 
 '20201229 - we have found cases where we have A2 populated with department and po box and A1 is blank.
 'We will now run a query to move a2 to A1 when A1 is blank and A2 is not.
 
    mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET [85_addr1]=[85_addr2], [85_addr2]=[85_addr1] " & _
              "WHERE [85_addr1] = '' and [85_addr2] <> '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    
    mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET [FA_addr1]=[FA_addr2], [FA_addr2]=[FA_addr1] " & _
              "WHERE [FA_addr1] = '' and [FA_addr2] <> '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
 '20201229 - end
  
  
     If flgClientBilling = "1" Or flgClientBilling = "3" Or flgClientBilling = "4" Then
        iret = ExecuteSP("Validate_Address_client " & "'" & strDB & "'", spErr)
     'ElseIf flgClientBilling = "3" Then
     '   iRet = ExecuteSP("Validate_Address_Pipeline", spErr)
     End If
     
     '20150225 - put this into the stored procedure.
     'mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET [85_addr1]=replace([85_addr1],'DEPT','DEPT ') " & _
     '          "WHERE [85_addr1] LIKE '%DEPT[0-9]%'"
     'x = ExecuteSQL2(mainQry, spErr, sqlRow)
     'mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET [85_addr1]=replace([85_addr1],'P O B','PO B') " & _
     '          "WHERE [85_addr1] LIKE '%P O BOX%'"
     'x = ExecuteSQL2(mainQry, spErr, sqlRow)
     'Stop
    '20150225 end

'20130715 - DJS - for WLT / VBA
'If flgClient_Export_Format = "VBA" Or flgClient_Export_Format = "WLT" Then
'
'    mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
'    "SET [85_Last_org] = [FA_Last_org] " & _
'    "where ([85_Addr1] = [FA_Addr1]) and ([85_Last_org] is null) or ([85_Last_org]  ='')"
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'
'20130719 - doing this too early for JPFarley - only gets the last name...
'    mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
'    "SET [FA_Last_org] = [85_Last_org] " & _
'    "where ([FA_Addr1] = [85_Addr1]) and ([FA_Last_org] is null) or ([FA_Last_org]  ='')"
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    
'End If
'20130715 - end DJS - for WLT / VBA

    
    
Populate_Bill_Street_Exit:
    Screen.MousePointer = vbDefault
    Exit Function

Populate_Bill_Street_Error:
    x = Error_Message("Auto Population Failed")
    GoTo Populate_Bill_Street_Exit

End Function
Function Tin_Addr_Switch()
'20140109
    If flgClientTinAddrSwitch = "Y" Then
        '20120209 - djs - adding logic for TIN/Addr switching.
        mainQry = "UPDATE i SET i.[85_Addr1] = t.Addr1, i.[85_addr2] = t.Addr2, i.[85_City] = t.City, i.[85_State] = t.State, i.[85_Zip] = t.Zip " & _
        "From " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers i join surehit.dbo.Client_Tin_Addr_Switch t on i.[85_SSN_TIN] = t.Tax_ID and i.client_code = t.client_code "
        x = ExecuteSQL2(mainQry, spErr, sqlRow)
    End If
'20140109 - end

'20190904
'20190903
        If UCase(STRCLIENT_CODE) = "UNITEDAG" Then
        'Stop
        '1 and 2 are no NPI
            'SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.outbound_edi_providers SET zp4_addr1 = p.out_addr1, zp4_addr2 = p.out_addr2, zp4_city = p.out_city, zp4_state = p.out_state, zp4_zip = left(p.out_zip,5), zp4_zip4 = '' " & _
                  "from " & STRCLIENT_CODE & ".dbo.outbound_edi_providers join " & STRCLIENT_CODE & ".dbo.UAG_Portal_NPI_TIN_Addr p " & _
                  "on " & STRCLIENT_CODE & ".dbo.outbound_edi_providers.[85_ssn_Tin] = p.Bill_tin and p.bill_npi is null "
            'x = ExecuteSQL2(SQL, spErr, sqlRow)
            
            'SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.outbound_edi_providers SET zp4_addr1_fa = p.out_addr1, zp4_leftovers_fa = p.out_addr1, zp4_city_fa = p.out_city, zp4_state_fa = p.out_state, zp4_zip_fa = left(p.out_zip,5), zp4_zip4_fa = '' " & _
                  "from " & STRCLIENT_CODE & ".dbo.outbound_edi_providers join " & STRCLIENT_CODE & ".dbo.UAG_Portal_NPI_TIN_Addr p " & _
                  "on " & STRCLIENT_CODE & ".dbo.outbound_edi_providers.[85_ssn_Tin] = p.Bill_tin and p.bill_npi is null and len(" & STRCLIENT_CODE & ".dbo.outbound_edi_providers.[82_first]) = 0 "
            'x = ExecuteSQL2(SQL, spErr, sqlRow)
            
        '3 and 4 are NPI is present in table
            'SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.outbound_edi_providers SET zp4_addr1 = p.out_addr1, zp4_addr2 = p.out_addr2, zp4_city = p.out_city, zp4_state = p.out_state, zp4_zip = left(p.out_zip,5), zp4_zip4 = '' " & _
                  "from " & STRCLIENT_CODE & ".dbo.outbound_edi_providers join " & STRCLIENT_CODE & ".dbo.UAG_Portal_NPI_TIN_Addr p " & _
                  "on " & STRCLIENT_CODE & ".dbo.outbound_edi_providers.[85_ssn_Tin] = p.Bill_tin and " & STRCLIENT_CODE & ".dbo.outbound_edi_providers.[npi] = p.bill_npi "
            'x = ExecuteSQL2(SQL, spErr, sqlRow)

            'SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.outbound_edi_providers SET zp4_addr1_fa = p.out_addr1, zp4_leftovers_fa = p.out_addr1, zp4_city_fa = p.out_city, zp4_state_fa = p.out_state, zp4_zip_fa = left(p.out_zip,5), zp4_zip4_fa = '' " & _
                  "from " & STRCLIENT_CODE & ".dbo.outbound_edi_providers join " & STRCLIENT_CODE & ".dbo.UAG_Portal_NPI_TIN_Addr p " & _
                  "on " & STRCLIENT_CODE & ".dbo.outbound_edi_providers.[85_ssn_Tin] = p.Bill_tin and len(" & STRCLIENT_CODE & ".dbo.outbound_edi_providers.[82_first]) = 0 and " & STRCLIENT_CODE & ".dbo.outbound_edi_providers.[npi] = p.bill_npi "
            'x = ExecuteSQL2(SQL, spErr, sqlRow)
                        
        End If
        '20190903 - end
'20190904 - end
End Function
Function Tin_Office_Addr_Xref()


'20121010 - copied from reg prog - does it need to be flag driven though?
'20120907 - djs - logic for flgTinOfficeAddrXref
If flgTinOfficeAddrXref = "Y" Or flgTinOfficeAddrXref = "y" Then
    'do the office first
    mainQry = "UPDATE i SET [85_last_org]=t.Office_Name " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers i JOIN surehit.dbo.Tin_Office_Addr_Xref t ON " & _
    "i.[85_SSN_Tin]=t.Tax_ID AND i.Client_Code =t.client_code " & _
    "where t.office_name is not null and rtrim(ltrim(t.office_name)) <> ''"

    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    'do the address next
    mainQry = "UPDATE i SET [85_Addr1]=t.Address_1, [85_Addr2] = t.Address_2, [85_City] = City, " & _
    "[85_State] = t.State, [85_Zip] = t.Zip " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers i JOIN surehit.dbo.Tin_Office_Addr_Xref t ON " & _
    "i.[85_SSN_Tin]=t.Tax_ID AND i.Client_Code =t.client_code " & _
    "where t.Address_1 is not null and rtrim(ltrim(t.Address_1)) <> '' " & _
    "and t.City is not null and rtrim(ltrim(t.City)) <> '' and t.state is not null and rtrim(ltrim(t.state)) <> '' and t.Zip is not null and rtrim(ltrim(t.Zip)) <> '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If
'20120907 - djs - end logic for flgTinOfficeAddrXref
'end 20121010
End Function
Function Address_Xref_Full_Match()

'20181204 - right here is where we are getting our duplication.  we need to now blank out addr2 when we do this.
'Stop
'20180618 - took the where's out.
'20181205 - adding addr2 to get values like leftovers...
    mainQry = "UPDATE i SET [zp4_addr1]=t.Addr1_out, [zp4_leftovers] = t.Addr2_out, [zp4_addr2] = t.Addr2_out, [zp4_city] = t.City_out, " & _
    "[zp4_state] = t.State_out, [zp4_zip] = t.Zip_out, [zp4_zip4] = t.Zip4_out, [zp4_county] = t.county_out, i.ZP4_DPVConfirm = t.ZP4_DPVConfirm " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers i JOIN surehit.dbo.Address_Xref_Full t ON " & _
    "i.[zp4_addr1]=t.[Addr1_in] and ltrim(rtrim(isnull(i.[zp4_leftovers],space(0))))= ltrim(rtrim(t.[Addr2_in])) AND i.[zp4_city] = t.City_in " & _
    "  " & _
    "and (t.always_allow is not null and t.always_allow <> 'Y')  "
    '"i.[zp4_addr1]=t.[Addr1_in] and i.[zp4_addr2]=t.[Addr2_in] AND i.[zp4_city] = t.City_in "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20180618 - we are going to do the FA_Address as well.
    mainQry = "UPDATE i SET [zp4_addr1_fa]=t.Addr1_out, [zp4_leftovers_fa] = t.Addr2_out, [zp4_city_fa] = t.City_out, " & _
    "[zp4_state_fa] = t.State_out, [zp4_zip_fa] = t.Zip_out, [zp4_zip4_fa] = t.Zip4_out, [zp4_county_fa] = t.county_out, i.ZP4_DPVConfirm_fa = t.ZP4_DPVConfirm " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers i JOIN surehit.dbo.Address_Xref_Full t ON " & _
    "i.[zp4_addr1_fa]=t.[Addr1_in] and ltrim(rtrim(isnull(i.[zp4_leftovers_fa],space(0))))= ltrim(rtrim(t.[Addr2_in])) AND i.[zp4_city_fa] = t.City_in " & _
    "  " & _
    "and (t.always_allow is not null and t.always_allow <> 'Y')   "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    
'20181024 - adding it based on teh 85 and FA
'20181205 - added [zp4_addr2] = t.Addr2_out,
mainQry = "UPDATE i SET " & _
"[zp4_addr1]=t.Addr1_out, [zp4_leftovers] = t.Addr2_out, [zp4_addr2] = t.Addr2_out, [zp4_city] = t.City_out, [zp4_state] = t.State_out, " & _
"[zp4_zip] = t.Zip_out, [zp4_zip4] = t.Zip4_out, [zp4_county] = t.county_out, i.ZP4_DPVConfirm = t.ZP4_DPVConfirm " & _
"FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers i " & _
"JOIN surehit.dbo.Address_Xref_Full t " & _
"ON i.[85_Addr1]=t.[Addr1_in] " & _
"AND i.[85_city] = t.City_in " & _
"and (t.always_allow is not null and t.always_allow <> 'Y') "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

    mainQry = "UPDATE i SET " & _
    "[zp4_addr1_fa]=t.Addr1_out, [zp4_leftovers_fa] = t.Addr2_out, [zp4_city_fa] = t.City_out, " & _
    "[zp4_state_fa] = t.State_out, [zp4_zip_fa] = t.Zip_out, [zp4_zip4_fa] = t.Zip4_out, [zp4_county_fa] = t.county_out, i.ZP4_DPVConfirm_fa = t.ZP4_DPVConfirm " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers i " & _
    "JOIN surehit.dbo.Address_Xref_Full t ON " & _
    "i.[fa_addr1]=t.[Addr1_in] " & _
    "and i.[fa_city] = t.City_in " & _
    "  " & _
    "and (t.always_allow is not null and t.always_allow <> 'Y')   "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    'Stop
'20181024 - end if

'For those clients that have all addresses, that we are using the snapshot table,
'we may have add something else here as well
'20180927 - update the SHL table too
    'SQL = "Insert into " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified " & _
    "(POS,[85_Last_Org],[FA_Last_Org],[Rendering_Name],[Addr1_in],[Addr2_in],[City_in], [State_in], [Zip_in],[ZP4_Addr1],[ZP4_Leftovers],[ZP4_City], [ZP4_State], [ZP4_Zip], [ZP4_Zip4], [ZP4_County], ZP4_Errors, ZP4_DPVConfirm) " & _
      "select bli_key,isnull([BillingOrgName],space(0)), isnull([LocationName],space(0)), " & _
      "left(replace(isnull([RenderingFirstName],space(0)) +' '+ isnull([RenderingMiddleInitial],space(0)) +' '+ isnull([RenderingLastName],space(0)) +' '+ isnull([RenderingSuffix],space(0)),'  ', ' '),75), " & _
      "isnull(ZP4_BillingAddress1,space(0)) , isnull(ZP4_BillingAddress2,space(0)), isnull(ZP4_BillingCity,space(0)), isnull(ZP4_BillingState,space(0)), isnull([ZP4_BillingZip],space(0)), '','','','','','', '', '', '' " & _
      "from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_SHL " & _
      "where ((ZP4_BillingDPVConfirm <> 'Y') and (ZP4_BillingDPVConfirm <> 'D')) or ZP4_BillingDPVConfirm is null "

'20181105 - jpfarley doesnt have this table
If flgClient_Export_Format = "VBA" And UCase(STRCLIENT_CODE) <> "JPFARLEY" Then
    mainQry = "UPDATE i SET [ZP4_BillingAddress1]=t.Addr1_out, [ZP4_BillingAddress2] = t.Addr2_out, [ZP4_BillingCity] = t.City_out, " & _
    "[ZP4_BillingState] = t.State_out, [ZP4_BillingZip] = t.Zip_out + t.Zip4_out, [ZP4_BillingCounty] = t.county_out, ZP4_BillingDPVConfirm = t.ZP4_DPVConfirm " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_SHL i JOIN surehit.dbo.Address_Xref_Full t ON " & _
    "i.[ZP4_BillingAddress1]=t.[Addr1_in] and ltrim(rtrim(isnull(i.[ZP4_BillingAddress2],space(0))))= ltrim(rtrim(t.[Addr2_in])) AND i.[ZP4_BillingCity] = t.City_in " & _
    "  " & _
    "and (t.always_allow is not null and t.always_allow <> 'Y')   "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    mainQry = "UPDATE i SET [ZP4_PayToAddress1]=t.Addr1_out, [ZP4_PayToAddress2] = t.Addr2_out, [ZP4_PayToCity] = t.City_out, " & _
    "[ZP4_PayToState] = t.State_out, [ZP4_PayToZip] = t.Zip_out + t.Zip4_out, [ZP4_PayToCounty] = t.county_out, ZP4_PayToDPVConfirm = t.ZP4_DPVConfirm " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_SHL i JOIN surehit.dbo.Address_Xref_Full t ON " & _
    "i.[ZP4_PayToAddress1]=t.[Addr1_in] and ltrim(rtrim(isnull(i.[ZP4_PayToAddress2],space(0))))= ltrim(rtrim(t.[Addr2_in])) AND i.[ZP4_PayToCity] = t.City_in " & _
    "  " & _
    "and (t.always_allow is not null and t.always_allow <> 'Y')   "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    mainQry = "UPDATE i SET [ZP4_LocationAddress1]=t.Addr1_out, [ZP4_LocationAddress2] = t.Addr2_out, [ZP4_LocationCity] = t.City_out, " & _
    "[ZP4_LocationState] = t.State_out, [ZP4_LocationZip] = t.Zip_out + t.Zip4_out, [ZP4_LocationCounty] = t.county_out, ZP4_LocationDPVConfirm = t.ZP4_DPVConfirm " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_SHL i JOIN surehit.dbo.Address_Xref_Full t ON " & _
    "i.[ZP4_LocationAddress1]=t.[Addr1_in] and ltrim(rtrim(isnull(i.[ZP4_LocationAddress2],space(0))))= ltrim(rtrim(t.[Addr2_in])) AND i.[ZP4_LocationCity] = t.City_in " & _
    "  " & _
    "and (t.always_allow is not null and t.always_allow <> 'Y')   "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
End If
'20180927 - end

End Function
Function Address_Xref_Full_Match_Single()

'20181204 - right here is where we are getting our duplication.  we need to now blank out addr2 when we do this.
'Stop
'20180618 - took the where's out.
'20181205 - adding addr2 to get values like leftovers...
    mainQry = "UPDATE i SET [zp4_addr1]=t.Addr1_out, [zp4_leftovers] = t.Addr2_out, [zp4_addr2] = t.Addr2_out, [zp4_city] = t.City_out, " & _
    "[zp4_state] = t.State_out, [zp4_zip] = t.Zip_out, [zp4_zip4] = t.Zip4_out, [zp4_county] = t.county_out, i.ZP4_DPVConfirm = t.ZP4_DPVConfirm " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers i JOIN surehit.dbo.Address_Xref_Full_Single t ON " & _
    "i.[zp4_addr1]=t.[Addr1_in] and ltrim(rtrim(isnull(i.[zp4_leftovers],space(0))))= ltrim(rtrim(t.[Addr2_in])) AND i.[zp4_city] = t.City_in " & _
    "  " & _
    "and (t.always_allow is not null and t.always_allow <> 'Y')  "
    '"i.[zp4_addr1]=t.[Addr1_in] and i.[zp4_addr2]=t.[Addr2_in] AND i.[zp4_city] = t.City_in "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20180618 - we are going to do the FA_Address as well.
    mainQry = "UPDATE i SET [zp4_addr1_fa]=t.Addr1_out, [zp4_leftovers_fa] = t.Addr2_out, [zp4_city_fa] = t.City_out, " & _
    "[zp4_state_fa] = t.State_out, [zp4_zip_fa] = t.Zip_out, [zp4_zip4_fa] = t.Zip4_out, [zp4_county_fa] = t.county_out, i.ZP4_DPVConfirm_fa = t.ZP4_DPVConfirm " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers i JOIN surehit.dbo.Address_Xref_Full_Single t ON " & _
    "i.[zp4_addr1_fa]=t.[Addr1_in] and ltrim(rtrim(isnull(i.[zp4_leftovers_fa],space(0))))= ltrim(rtrim(t.[Addr2_in])) AND i.[zp4_city_fa] = t.City_in " & _
    "  " & _
    "and (t.always_allow is not null and t.always_allow <> 'Y')   "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    
'20181024 - adding it based on teh 85 and FA
'20181205 - added [zp4_addr2] = t.Addr2_out,
mainQry = "UPDATE i SET " & _
"[zp4_addr1]=t.Addr1_out, [zp4_leftovers] = t.Addr2_out, [zp4_addr2] = t.Addr2_out, [zp4_city] = t.City_out, [zp4_state] = t.State_out, " & _
"[zp4_zip] = t.Zip_out, [zp4_zip4] = t.Zip4_out, [zp4_county] = t.county_out, i.ZP4_DPVConfirm = t.ZP4_DPVConfirm " & _
"FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers i " & _
"JOIN surehit.dbo.Address_Xref_Full_Single t " & _
"ON i.[85_Addr1]=t.[Addr1_in] " & _
"AND i.[85_city] = t.City_in " & _
"and (t.always_allow is not null and t.always_allow <> 'Y') "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

    mainQry = "UPDATE i SET " & _
    "[zp4_addr1_fa]=t.Addr1_out, [zp4_leftovers_fa] = t.Addr2_out, [zp4_city_fa] = t.City_out, " & _
    "[zp4_state_fa] = t.State_out, [zp4_zip_fa] = t.Zip_out, [zp4_zip4_fa] = t.Zip4_out, [zp4_county_fa] = t.county_out, i.ZP4_DPVConfirm_fa = t.ZP4_DPVConfirm " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers i " & _
    "JOIN surehit.dbo.Address_Xref_Full_Single t ON " & _
    "i.[fa_addr1]=t.[Addr1_in] " & _
    "and i.[fa_city] = t.City_in " & _
    "  " & _
    "and (t.always_allow is not null and t.always_allow <> 'Y')   "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    'Stop
'20181024 - end if

'For those clients that have all addresses, that we are using the snapshot table,
'we may have add something else here as well
'20180927 - update the SHL table too
    'SQL = "Insert into " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified " & _
    "(POS,[85_Last_Org],[FA_Last_Org],[Rendering_Name],[Addr1_in],[Addr2_in],[City_in], [State_in], [Zip_in],[ZP4_Addr1],[ZP4_Leftovers],[ZP4_City], [ZP4_State], [ZP4_Zip], [ZP4_Zip4], [ZP4_County], ZP4_Errors, ZP4_DPVConfirm) " & _
      "select bli_key,isnull([BillingOrgName],space(0)), isnull([LocationName],space(0)), " & _
      "left(replace(isnull([RenderingFirstName],space(0)) +' '+ isnull([RenderingMiddleInitial],space(0)) +' '+ isnull([RenderingLastName],space(0)) +' '+ isnull([RenderingSuffix],space(0)),'  ', ' '),75), " & _
      "isnull(ZP4_BillingAddress1,space(0)) , isnull(ZP4_BillingAddress2,space(0)), isnull(ZP4_BillingCity,space(0)), isnull(ZP4_BillingState,space(0)), isnull([ZP4_BillingZip],space(0)), '','','','','','', '', '', '' " & _
      "from " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_SHL " & _
      "where ((ZP4_BillingDPVConfirm <> 'Y') and (ZP4_BillingDPVConfirm <> 'D')) or ZP4_BillingDPVConfirm is null "

'20181105 - jpfarley doesnt have this table
If flgClient_Export_Format = "VBA" And UCase(STRCLIENT_CODE) <> "JPFARLEY" Then
    mainQry = "UPDATE i SET [ZP4_BillingAddress1]=t.Addr1_out, [ZP4_BillingAddress2] = t.Addr2_out, [ZP4_BillingCity] = t.City_out, " & _
    "[ZP4_BillingState] = t.State_out, [ZP4_BillingZip] = t.Zip_out + t.Zip4_out, [ZP4_BillingCounty] = t.county_out, ZP4_BillingDPVConfirm = t.ZP4_DPVConfirm " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_SHL i JOIN surehit.dbo.Address_Xref_Full_Single t ON " & _
    "i.[ZP4_BillingAddress1]=t.[Addr1_in] and ltrim(rtrim(isnull(i.[ZP4_BillingAddress2],space(0))))= ltrim(rtrim(t.[Addr2_in])) AND i.[ZP4_BillingCity] = t.City_in " & _
    "  " & _
    "and (t.always_allow is not null and t.always_allow <> 'Y')   "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    mainQry = "UPDATE i SET [ZP4_PayToAddress1]=t.Addr1_out, [ZP4_PayToAddress2] = t.Addr2_out, [ZP4_PayToCity] = t.City_out, " & _
    "[ZP4_PayToState] = t.State_out, [ZP4_PayToZip] = t.Zip_out + t.Zip4_out, [ZP4_PayToCounty] = t.county_out, ZP4_PayToDPVConfirm = t.ZP4_DPVConfirm " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_SHL i JOIN surehit.dbo.Address_Xref_Full_Single t ON " & _
    "i.[ZP4_PayToAddress1]=t.[Addr1_in] and ltrim(rtrim(isnull(i.[ZP4_PayToAddress2],space(0))))= ltrim(rtrim(t.[Addr2_in])) AND i.[ZP4_PayToCity] = t.City_in " & _
    "  " & _
    "and (t.always_allow is not null and t.always_allow <> 'Y')   "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    mainQry = "UPDATE i SET [ZP4_LocationAddress1]=t.Addr1_out, [ZP4_LocationAddress2] = t.Addr2_out, [ZP4_LocationCity] = t.City_out, " & _
    "[ZP4_LocationState] = t.State_out, [ZP4_LocationZip] = t.Zip_out + t.Zip4_out, [ZP4_LocationCounty] = t.county_out, ZP4_LocationDPVConfirm = t.ZP4_DPVConfirm " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers_SHL i JOIN surehit.dbo.Address_Xref_Full_Single t ON " & _
    "i.[ZP4_LocationAddress1]=t.[Addr1_in] and ltrim(rtrim(isnull(i.[ZP4_LocationAddress2],space(0))))= ltrim(rtrim(t.[Addr2_in])) AND i.[ZP4_LocationCity] = t.City_in " & _
    "  " & _
    "and (t.always_allow is not null and t.always_allow <> 'Y')   "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
End If
'20180927 - end

End Function

Function Address_switching()
'Dim iret
'StartTime = Now
'iret = ExecuteSP("Address_Too_Long_Client_non_VBA " & "'" & strDB & "'", spErr)
'endtime = Now
'totaltime = endtime - StartTime


'20170727 - was going to put these in a stored procedure.
'20130206 - DJS - FA Leftovers are not being populated in some cases of non-validation so...
        mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set ZP4_leftovers_FA = FA_Addr2 " & _
        "where (zp4_leftovers_fa is null or zp4_leftovers_fa  = '') and (zp4_DPVConfirm_fa is null or zp4_DPVConfirm_fa = '') and (FA_Addr2 <> '') "
        x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130206 - end

'        'DJS - 20090806 - Calling table to see what address should be left alone.
        mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set ZP4_Addr1_FA = FA_Addr1 " & _
        "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers, Reverse_Addr_Validate " & _
        "where zp4_leftovers_fa like '%'+ Reverse_Addr_Validate.keyword +'%'"
        x = ExecuteSQL2(mainQry, spErr, sqlRow)

'Stop

'        'DJS - 20090806 - Calling table to see what address should be left alone.
        mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set ZP4_Addr1 = [85_Addr1] " & _
        "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers, Reverse_Addr_Validate " & _
        "where zp4_leftovers like '%'+ Reverse_Addr_Validate.keyword +'%'"
        x = ExecuteSQL2(mainQry, spErr, sqlRow)
        'end DJS - 20090806

'Stop



'20160825 - paragon logic
'20160712 - paragon
'20170227 / 20161227 - added BAC to this as well
''20170316 - Adding PERFORMANCEHEALTH to this as well
'20170725 - Adding ALLEGEANT to this as well
'If UCase(STRCLIENT_CODE) = "PARAGON" Or UCase(STRCLIENT_CODE) = "BAC" Or UCase(STRCLIENT_CODE) = "PERFORMANCEHEALTH" Then
'20171018 - adding IBA182_VBA to this as well
If UCase(STRCLIENT_CODE) = "PARAGON" Or UCase(STRCLIENT_CODE) = "BAC" Or UCase(STRCLIENT_CODE) = "PERFORMANCEHEALTH" Or UCase(STRCLIENT_CODE) = "ALLEGEANT" Or UCase(STRCLIENT_CODE) = "IBA182_VBA" Then

'If UCase(STRCLIENT_CODE) = "PARAGON" Then
'we've got the extra address set we need to verify,
'so we will update our fields in inbound_edi_providers_shl and copy the other set over and call ZP4 again
'Stop
'mainQry = "update " & STRCLIENT_CODE & ".dbo.luminx1 " & _
          "set addr2 = left(right(addr1, 3) + ' ' + rtrim(ltrim(Addr2)), 25), " & _
          "addr1 = left(Addr1, len(addr1) - 4) " & _
          "where right(addr1, 4) = ' STE' "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)

'update SHL with our ZP4 PayTo and Location values
'orig:
'    mainQry = "UPDATE p SET p.ZP4_PayToAddress1 = i.ZP4_Addr1, p.ZP4_PayToAddress2 = i.ZP4_Addr2, " & _
        "p.ZP4_PayToCity = i.ZP4_City, p.ZP4_PayToState = i.ZP4_State, p.ZP4_PayToZip = i.ZP4_Zip + i.ZP4_Zip4, p.ZP4_PayToCounty = i.ZP4_County, p.ZP4_PayToDPVConfirm = i.ZP4_DPVConfirm, " & _
        "p.ZP4_LocationAddress1 = i.ZP4_Addr1_FA, p.ZP4_LocationAddress2 = i.ZP4_Leftovers_FA, " & _
        "p.ZP4_LocationCity = i.ZP4_City_FA, p.ZP4_LocationState = i.ZP4_State_FA, p.ZP4_LocationZip = i.ZP4_Zip_FA + i.ZP4_Zip4_FA, p.ZP4_LocationCounty = i.ZP4_County_FA, p.ZP4_LocationDPVConfirm = i.ZP4_DPVConfirm_FA " & _
        "FROM " & STRCLIENT_CODE & ".dbo.inbound_edi_providers_SHL p JOIN " & STRCLIENT_CODE & ".dbo.inbound_edi_providers i ON p.bli_key=i.bli_key"

'20160809- changing this:
'orig:
'    mainQry = "UPDATE p SET p.ZP4_PayToAddress1 = i.ZP4_Addr1, p.ZP4_PayToAddress2 = i.ZP4_Addr2, " & _
        "p.ZP4_PayToCity = i.ZP4_City, p.ZP4_PayToState = i.ZP4_State, p.ZP4_PayToZip = i.ZP4_Zip + i.ZP4_Zip4, p.ZP4_PayToCounty = i.ZP4_County, p.ZP4_PayToDPVConfirm = i.ZP4_DPVConfirm, " & _
        "p.ZP4_BillingAddress1 = i.ZP4_Addr1_FA, p.ZP4_BillingAddress2 = i.ZP4_Leftovers_FA, " & _
        "p.ZP4_BillingCity = i.ZP4_City_FA, p.ZP4_BillingState = i.ZP4_State_FA, p.ZP4_BillingZip = i.ZP4_Zip_FA + i.ZP4_Zip4_FA, p.ZP4_BillingCounty = i.ZP4_County_FA, p.ZP4_BillingDPVConfirm = i.ZP4_DPVConfirm_FA " & _
        "FROM " & STRCLIENT_CODE & ".dbo.inbound_edi_providers_SHL p JOIN " & STRCLIENT_CODE & ".dbo.inbound_edi_providers i ON p.bli_key=i.bli_key"
'Stop

    mainQry = "UPDATE p SET p.ZP4_PayToAddress1 = i.ZP4_Addr1, p.ZP4_PayToAddress2 = i.ZP4_Addr2, " & _
        "p.ZP4_PayToCity = i.ZP4_City, p.ZP4_PayToState = i.ZP4_State, p.ZP4_PayToZip = i.ZP4_Zip + i.ZP4_Zip4, p.ZP4_PayToCounty = i.ZP4_County, p.ZP4_PayToDPVConfirm = i.ZP4_DPVConfirm, " & _
        "p.ZP4_LocationAddress1 = i.ZP4_Addr1_FA, p.ZP4_LocationAddress2 = i.ZP4_Leftovers_FA, " & _
        "p.ZP4_LocationCity = i.ZP4_City_FA, p.ZP4_LocationState = i.ZP4_State_FA, p.ZP4_LocationZip = i.ZP4_Zip_FA + isnull(i.ZP4_Zip4_FA,space(0)), p.ZP4_LocationCounty = i.ZP4_County_FA, p.ZP4_LocationDPVConfirm = i.ZP4_DPVConfirm_FA " & _
        "FROM " & STRCLIENT_CODE & ".dbo.inbound_edi_providers_SHL p JOIN " & STRCLIENT_CODE & ".dbo.inbound_edi_providers i ON p.bli_key=i.bli_key"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    
'end 20160809
'Stop
    '20160712 - this does the billing and location
    'mainQry = "UPDATE p SET p.ZP4_BillingAddress1 = i.ZP4_Addr1, p.ZP4_BillingAddress2 = i.ZP4_Leftovers + ' ' + i.ZP4_Addr2, " & _
        "p.ZP4_BillingCity = i.ZP4_City, p.ZP4_BillingState = i.ZP4_State, p.ZP4_BillingZip = i.ZP4_Zip + i.ZP4_Zip4, p.ZP4_BillingCounty = i.ZP4_County, p.ZP4_BillingDPVConfirm = i.ZP4_DPVConfirm, " & _
        "p.ZP4_LocationAddress1 = i.ZP4_Addr1_FA, p.ZP4_LocationAddress2 = i.ZP4_Leftovers_FA, " & _
        "p.ZP4_LocationCity = i.ZP4_City_FA, p.ZP4_LocationState = i.ZP4_State_FA, p.ZP4_LocationZip = i.ZP4_Zip_FA + i.ZP4_Zip4_FA, p.ZP4_LocationCounty = i.ZP4_County_FA, p.ZP4_LocationDPVConfirm = i.ZP4_DPVConfirm_FA " & _
        "FROM " & STRCLIENT_CODE & ".dbo.inbound_edi_providers_SHL p JOIN " & STRCLIENT_CODE & ".dbo.inbound_edi_providers i ON p.bli_key=i.bli_key"
    'x = ExecuteSQL2(mainQry, spErr, sqlRow)

'blank what we have in inbound to do our Billing
'orig:
'    mainQry = "UPDATE i SET i.ZP4_Addr1 = '', i.ZP4_Leftovers = '', i.ZP4_Addr2 = '', " & _
        "i.ZP4_City = '', i.ZP4_State = '', i.ZP4_Zip = '', i.ZP4_Zip4 = '' , i.ZP4_County = '', i.ZP4_DPVConfirm = ''," & _
        "i.[85_Addr1] = p.BillingAddress1, i.[85_Addr2] = p.BillingAddress2, " & _
        "i.[85_City] = p.BillingCity, i.[85_State] = p.BillingState, i.[85_Zip] = p.BillingZip, i.[85_Country] = '' " & _
        "FROM " & STRCLIENT_CODE & ".dbo.inbound_edi_providers i JOIN " & STRCLIENT_CODE & ".dbo.inbound_edi_providers_SHL p ON i.bli_key=p.bli_key"

'20160809- changing this:
'orig:      mainQry = "UPDATE i SET i.ZP4_Addr1 = '', i.ZP4_Leftovers = '', i.ZP4_Addr2 = '', " & _
        "i.ZP4_City = '', i.ZP4_State = '', i.ZP4_Zip = '', i.ZP4_Zip4 = '' , i.ZP4_County = '', i.ZP4_DPVConfirm = ''," & _
        "i.[85_Addr1] = p.LocationAddress1, i.[85_Addr2] = p.LocationAddress2, " & _
        "i.[85_City] = p.LocationCity, i.[85_State] = p.LocationState, i.[85_Zip] = p.LocationZip, i.[85_Country] = '' " & _
        "FROM " & STRCLIENT_CODE & ".dbo.inbound_edi_providers i JOIN " & STRCLIENT_CODE & ".dbo.inbound_edi_providers_SHL p ON i.bli_key=p.bli_key"
'Stop
    mainQry = "UPDATE i SET i.ZP4_Addr1 = '', i.ZP4_Leftovers = '', i.ZP4_Addr2 = '', " & _
        "i.ZP4_City = '', i.ZP4_State = '', i.ZP4_Zip = '', i.ZP4_Zip4 = '' , i.ZP4_County = '', i.ZP4_DPVConfirm = ''," & _
        "i.[85_Addr1] = left(p.BillingAddress1,50), i.[85_Addr2] = left(p.BillingAddress2,50), " & _
        "i.[85_City] = p.BillingCity, i.[85_State] = p.BillingState, i.[85_Zip] = p.BillingZip, i.[85_Country] = '' " & _
        "FROM " & STRCLIENT_CODE & ".dbo.inbound_edi_providers i JOIN " & STRCLIENT_CODE & ".dbo.inbound_edi_providers_SHL p ON i.bli_key=p.bli_key"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

'now we call the ZP4 again for the Billing
'20200111 - need to call the New_AddrCOM for WinBook
'Run_ZP4_SH
'20220802 - emergency bypass
New_AddrCOM

'20180925 - this is where we removed the 20180914 for VBA
'Stop
'Stop
'Stop
'update SHL with our ZP4 Billing values

'20160809
'orig:
'    mainQry = "UPDATE p SET p.ZP4_LocationAddress1 = i.ZP4_Addr1, p.ZP4_LocationAddress2 = i.ZP4_Addr2, " & _
        "p.ZP4_LocationCity = i.ZP4_City, p.ZP4_LocationState = i.ZP4_State, p.ZP4_LocationZip = i.ZP4_Zip + i.ZP4_Zip4, p.ZP4_LocationCounty = i.ZP4_County, p.ZP4_LocationDPVConfirm = i.ZP4_DPVConfirm " & _
        "FROM " & STRCLIENT_CODE & ".dbo.inbound_edi_providers_SHL p JOIN " & STRCLIENT_CODE & ".dbo.inbound_edi_providers i ON p.bli_key=i.bli_key"

'Stop
    mainQry = "UPDATE p SET p.ZP4_BillingAddress1 = i.ZP4_Addr1, p.ZP4_BillingAddress2 = i.ZP4_Addr2, " & _
        "p.ZP4_BillingCity = i.ZP4_City, p.ZP4_BillingState = i.ZP4_State, p.ZP4_BillingZip = i.ZP4_Zip + isnull(i.ZP4_Zip4,space(0)), p.ZP4_BillingCounty = i.ZP4_County, p.ZP4_BillingDPVConfirm = i.ZP4_DPVConfirm " & _
        "FROM " & STRCLIENT_CODE & ".dbo.inbound_edi_providers_SHL p JOIN " & STRCLIENT_CODE & ".dbo.inbound_edi_providers i ON p.bli_key=i.bli_key"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    
'Stop
    
'update inbound with values from the Billing
'    mainQry = "UPDATE i SET i.ZP4_Addr1 = p.ZP4_BillingAddress1,  i.ZP4_Addr2 = p.ZP4_PayToAddress2, " & _
'        "i.ZP4_City = p.ZP4_PayToCity, i.ZP4_State = p.ZP4_PayToState , i.ZP4_Zip = left(p.ZP4_PayToZip,5), i.ZP4_Zip4, p.ZP4_PayToCounty = i.ZP4_County, p.ZP4_PayToDPVConfirm = i.ZP4_DPVConfirm " & _
'        "FROM " & STRCLIENT_CODE & ".dbo.inbound_edi_providers_SHL p JOIN " & STRCLIENT_CODE & ".dbo.inbound_edi_providers i ON p.bli_key=i.bli_key"
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)

'Stop

'20160726 - now lets set our Billing and Location addresses as we would expect.
'20160809 - comment this out
'Stop 'maybe not.
'mainQry = "update i set i.[85_addr1] = i.[fa_addr1], i.[85_addr2] = i.[fa_addr2], i.[85_city] = i.[fa_city], i.[85_state] = i.[fa_state], i.[85_zip] = i.[fa_zip]," & _
          "i.[fa_addr1] = i.[85_addr1], i.[fa_addr2] = i.[85_addr2], i.[fa_city] = i.[85_city], i.[fa_state] = i.[85_state], i.[fa_zip] = i.[85_zip]," & _
          "i.[zp4_addr1] = i.[zp4_addr1_fa], i.[zp4_addr2] = '', i.[zp4_city] = i.[zp4_city_fa], i.[zp4_state] = i.[zp4_state_fa], i.[zp4_zip] = i.[zp4_zip_fa], i.[zp4_zip4] = i.[zp4_zip4_fa], i.[zp4_county] = i.[zp4_county_fa],i.[zp4_leftovers] = i.[zp4_leftovers_fa],i.[zp4_dpvconfirm] = i.[zp4_dpvconfirm_fa], i.[zp4_errors] = i.[zp4_errors_fa]," & _
          "i.[zp4_addr1_fa] = i.[zp4_addr1], i.[zp4_city_fa] = i.[zp4_city], i.[zp4_state_fa] = i.[zp4_state], i.[zp4_zip_fa] = i.[zp4_zip], i.[zp4_zip4_fa] = i.[zp4_zip4], i.[zp4_county_fa] = i.[zp4_county],i.[zp4_leftovers_fa] = i.[zp4_leftovers],i.[zp4_dpvconfirm_fa] = i.[zp4_dpvconfirm], i.[zp4_errors_fa] = i.[zp4_errors] from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers i "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)


'20160726 - end
End If
'20160712 - paragon
'20160825 - end

'20140109 - special for Sue at PSE006
'can you think of another way to do this?
'It drops the leading zero upon Addr verification, so cant put in Addr switch table.
    If STRCLIENT_CODE = "PSE006" Then

        mainQry = "UPDATE i SET i.zp4_Addr1 = 'PO BOX 091700' From " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers i where i.zp4_Addr1 = 'PO BOX 91700-091700'"
        x = ExecuteSQL2(mainQry, spErr, sqlRow)
        mainQry = "UPDATE i SET i.zp4_Addr1_FA = 'PO BOX 091700' From " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers i where i.zp4_Addr1_FA = 'PO BOX 91700-091700'"
        x = ExecuteSQL2(mainQry, spErr, sqlRow)
        
        mainQry = "UPDATE i SET i.zp4_Addr1 = 'PO BOX 091700' From " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers i where i.zp4_Addr1 = 'PO BOX 91700091700'"
        x = ExecuteSQL2(mainQry, spErr, sqlRow)
        mainQry = "UPDATE i SET i.zp4_Addr1_FA = 'PO BOX 091700' From " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers i where i.zp4_Addr1_FA = 'PO BOX 91700091700'"
        x = ExecuteSQL2(mainQry, spErr, sqlRow)
        
        '20140304 - had issue in prod/test with leading zero not in test, but was in prod.
        mainQry = "UPDATE i SET i.zp4_Addr1 = 'PO BOX 091700' From " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers i where i.zp4_Addr1 = 'PO BOX 91700'"
        x = ExecuteSQL2(mainQry, spErr, sqlRow)
        mainQry = "UPDATE i SET i.zp4_Addr1_FA = 'PO BOX 091700' From " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers i where i.zp4_Addr1_FA = 'PO BOX 91700'"
        x = ExecuteSQL2(mainQry, spErr, sqlRow)

    End If
'20140109

End Function

Function Address_Too_Long()

'x = ExecuteSP("Address_Too_Long", spErr)
x = ExecuteSP("Address_Too_Long_client" & "'" & strDB & "'", spErr)
If x = 2 Then 'we need an error message
'GoTo SP_SQL_Error
'20130304
If Len(Err.Description) > 0 Then
        If InStr(1, UCase(Err.Description), "DUPLICATE") = 0 Then
            'myERR = "SP Error on **" & SQL & "**" & vbCrLf & Err.Number & vbCrLf & Err.Description
            'ExecuteSP = 2
            x = MsgBox(spErr & vbCrLf & vbCrLf & "Whatcha wanna do?  Choose OK to continue to next file and CANCEL to end the program.", vbOKCancel, "Houston, we have a problem... ERROR")
            mainQry = "if exists (select * from tempdb..sysobjects where name = '##ReProcess') drop table ##ReProcess"
            x = ExecuteSQL2(mainQry, spErr, sqlRow)
            spErr = ""
        Else
            x = 0
            Err.Number = 0
            'ExecuteSP = 0
            myERR = ""
        End If
 
    End If
'20130304 - end
'    x = MsgBox(spErr & vbCrLf & vbCrLf & "Whatcha wanna do?  Choose OK to continue to next file and CANCEL to end the program.", vbOKCancel, "Big Ass ERROR")
'    mainQry = "if exists (select * from tempdb..sysobjects where name = '##ReProcess') drop table ##ReProcess"
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'    spErr = ""
End If

End Function
Function Address_hit_Address_Xref_table()

'20210106 - if we have a blank a1, but a2, put a2 in a1

        mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set [85_Addr1] = [85_Addr2], [85_Addr2] = [85_addr1] " & _
        "where trim(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[85_addr1]) = '' and trim(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[85_addr2]) <> '' "
        x = ExecuteSQL2(mainQry, spErr, sqlRow)

        mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set [FA_Addr1] = [FA_Addr2], [FA_Addr2] = [FA_addr1] " & _
        "where trim(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[FA_addr1]) = '' and trim(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[FA_addr2]) <> '' "
        x = ExecuteSQL2(mainQry, spErr, sqlRow)
        
        'now lets break out PO BOX as A1 if not the first address
        '20230907 - added the left 50 restraint to addr2
        mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & _
                  "[85_Addr1] = right([85_addr1], len([85_addr1]) - charindex('PO BOX', [85_Addr1]) + 1), " & _
                  "[85_Addr2] = left(rtrim(ltrim([85_Addr2] + ' ' + left([85_addr1], charindex('PO BOX', [85_Addr1]) - 1))),50) " & _
                  "where [85_addr1] like '%PO BOX%' "
        x = ExecuteSQL2(mainQry, spErr, sqlRow)
        '20230907 - added the left 50 restraint to addr2
        mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & _
                  "[FA_Addr1] = right([FA_addr1], len([FA_addr1]) - charindex('PO BOX', [FA_Addr1]) + 1), " & _
                  "[FA_Addr2] = left(rtrim(ltrim([FA_Addr2] + ' ' + left([FA_addr1], charindex('PO BOX', [FA_Addr1]) - 1))),50) " & _
                  "where [FA_addr1] like '%PO BOX%' "
        x = ExecuteSQL2(mainQry, spErr, sqlRow)
        '20210106 - end

'20130614 - moved up here, to do the 85_addr's before verification:
        mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set [85_Addr1] = surehit.dbo.Address_Xref.Addr1_out, [85_Addr2] = surehit.dbo.Address_Xref.Addr2_out " & _
        "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers join surehit.dbo.Address_Xref " & _
        "on " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[85_Addr1] = surehit.dbo.Address_Xref.Addr1_in and " & _
        " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[85_Addr2] = surehit.dbo.Address_Xref.Addr2_in where (surehit.dbo.Address_Xref.always_allow <> 'y' and surehit.dbo.Address_Xref.always_allow <> 'Y') or surehit.dbo.Address_Xref.always_allow is null"
        x = ExecuteSQL2(mainQry, spErr, sqlRow)
        
        mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set [FA_Addr1] = surehit.dbo.Address_Xref.Addr1_out, [FA_Addr2] = surehit.dbo.Address_Xref.Addr2_out " & _
        "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers join surehit.dbo.Address_Xref " & _
        "on " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.FA_Addr1 = surehit.dbo.Address_Xref.Addr1_in and " & _
        " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.FA_Addr2 = surehit.dbo.Address_Xref.Addr2_in where (surehit.dbo.Address_Xref.always_allow <> 'y' and surehit.dbo.Address_Xref.always_allow <> 'Y') or surehit.dbo.Address_Xref.always_allow is null"
        x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130614 - end

'20130614 - comment out since we are doing this before Addr verification
        mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set ZP4_Addr1 = surehit.dbo.Address_Xref.Addr1_out, ZP4_Addr2 = surehit.dbo.Address_Xref.Addr2_out " & _
        "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers join surehit.dbo.Address_Xref " & _
        "on " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.ZP4_Addr1 = surehit.dbo.Address_Xref.Addr1_in and " & _
        " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.ZP4_Addr2 = surehit.dbo.Address_Xref.Addr2_in where (surehit.dbo.Address_Xref.always_allow <> 'y' and surehit.dbo.Address_Xref.always_allow <> 'Y') or surehit.dbo.Address_Xref.always_allow is null"
        x = ExecuteSQL2(mainQry, spErr, sqlRow)
        
        mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set ZP4_Addr1_FA = surehit.dbo.Address_Xref.Addr1_out, ZP4_Leftovers_FA = surehit.dbo.Address_Xref.Addr2_out " & _
        "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers join surehit.dbo.Address_Xref " & _
        "on " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.ZP4_Addr1_FA = surehit.dbo.Address_Xref.Addr1_in and " & _
        " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.ZP4_Leftovers_FA = surehit.dbo.Address_Xref.Addr2_in where (surehit.dbo.Address_Xref.always_allow <> 'y' and surehit.dbo.Address_Xref.always_allow <> 'Y') or surehit.dbo.Address_Xref.always_allow is null"
        x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20130614 - end comment out

End Function
Function UAG_Portal_NPI_TIN_Addr_Logic()
'20190904 - for UnitedAg
'20120726 - add function to update zp4_addr1 w/ Address_Xref table values.

            SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET zp4_addr1 = p.out_addr1, zp4_addr2 = p.out_addr2, zp4_city = p.out_city, zp4_state = p.out_state, zp4_zip = left(p.out_zip,5), zp4_zip4 = '' " & _
                  "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers join " & STRCLIENT_CODE & ".dbo.UAG_Portal_NPI_TIN_Addr p " & _
                  "on " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[85_ssn_Tin] = p.Bill_tin and p.bill_npi is null and len(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[82_first]) > 0"
            x = ExecuteSQL2(SQL, spErr, sqlRow)
            
            SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET zp4_addr1_fa = p.out_addr1, zp4_leftovers_fa = p.out_addr2, zp4_city_fa = p.out_city, zp4_state_fa = p.out_state, zp4_zip_fa = left(p.out_zip,5), zp4_zip4_fa = '' " & _
                  "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers join " & STRCLIENT_CODE & ".dbo.UAG_Portal_NPI_TIN_Addr p " & _
                  "on " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[85_ssn_Tin] = p.Bill_tin and p.bill_npi is null and len(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[82_first]) = 0 "
            x = ExecuteSQL2(SQL, spErr, sqlRow)
            
        '3 and 4 are NPI is present in table
            SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET zp4_addr1 = p.out_addr1, zp4_addr2 = p.out_addr2, zp4_city = p.out_city, zp4_state = p.out_state, zp4_zip = left(p.out_zip,5), zp4_zip4 = '' " & _
                  "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers join " & STRCLIENT_CODE & ".dbo.UAG_Portal_NPI_TIN_Addr p " & _
                  "on " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[85_ssn_Tin] = p.Bill_tin and " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[82_npi] = p.bill_npi "
            x = ExecuteSQL2(SQL, spErr, sqlRow)

            SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET zp4_addr1_fa = p.out_addr1, zp4_leftovers_fa = p.out_addr2, zp4_city_fa = p.out_city, zp4_state_fa = p.out_state, zp4_zip_fa = left(p.out_zip,5), zp4_zip4_fa = '' " & _
                  "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers join " & STRCLIENT_CODE & ".dbo.UAG_Portal_NPI_TIN_Addr p " & _
                  "on " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[85_ssn_Tin] = p.Bill_tin and " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[85_npi] = p.bill_npi " & _
                  "and len(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[82_first]) = 0 "
            x = ExecuteSQL2(SQL, spErr, sqlRow)
            
'            SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET zp4_addr1_fa = p.out_addr1, zp4_leftovers_fa = p.out_addr1, zp4_city_fa = p.out_city, zp4_state_fa = p.out_state, zp4_zip_fa = left(p.out_zip,5), zp4_zip4_fa = '' " & _
                  "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers join " & STRCLIENT_CODE & ".dbo.UAG_Portal_NPI_TIN_Addr p " & _
                  "on " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[85_ssn_Tin] = p.Bill_tin and len(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[82_first]) = 0 and " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[85_npi] = p.bill_npi "
'            x = ExecuteSQL2(SQL, spErr, sqlRow)
'Stop
'20130614 - moved up here, to do the 85_addr's before verification:
'        mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set [85_Addr1] = surehit.dbo.Address_Xref.Addr1_out, [85_Addr2] = surehit.dbo.Address_Xref.Addr2_out " & _
        "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers join surehit.dbo.Address_Xref " & _
        "on " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[85_Addr1] = surehit.dbo.Address_Xref.Addr1_in and " & _
        " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[85_Addr2] = surehit.dbo.Address_Xref.Addr2_in where (surehit.dbo.Address_Xref.always_allow <> 'y' and surehit.dbo.Address_Xref.always_allow <> 'Y') or surehit.dbo.Address_Xref.always_allow is null"
'        x = ExecuteSQL2(mainQry, spErr, sqlRow)
        
'        mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set [FA_Addr1] = surehit.dbo.Address_Xref.Addr1_out, [FA_Addr2] = surehit.dbo.Address_Xref.Addr2_out " & _
        "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers join surehit.dbo.Address_Xref " & _
        "on " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.FA_Addr1 = surehit.dbo.Address_Xref.Addr1_in and " & _
        " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.FA_Addr2 = surehit.dbo.Address_Xref.Addr2_in where (surehit.dbo.Address_Xref.always_allow <> 'y' and surehit.dbo.Address_Xref.always_allow <> 'Y') or surehit.dbo.Address_Xref.always_allow is null"
'        x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130614 - end

'20130614 - comment out since we are doing this before Addr verification
'        mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set ZP4_Addr1 = surehit.dbo.Address_Xref.Addr1_out, ZP4_Addr2 = surehit.dbo.Address_Xref.Addr2_out " & _
        "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers join surehit.dbo.Address_Xref " & _
        "on " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.ZP4_Addr1 = surehit.dbo.Address_Xref.Addr1_in and " & _
        " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.ZP4_Addr2 = surehit.dbo.Address_Xref.Addr2_in where (surehit.dbo.Address_Xref.always_allow <> 'y' and surehit.dbo.Address_Xref.always_allow <> 'Y') or surehit.dbo.Address_Xref.always_allow is null"
'        x = ExecuteSQL2(mainQry, spErr, sqlRow)
        
'        mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set ZP4_Addr1_FA = surehit.dbo.Address_Xref.Addr1_out, ZP4_Leftovers_FA = surehit.dbo.Address_Xref.Addr2_out " & _
        "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers join surehit.dbo.Address_Xref " & _
        "on " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.ZP4_Addr1_FA = surehit.dbo.Address_Xref.Addr1_in and " & _
        " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.ZP4_Leftovers_FA = surehit.dbo.Address_Xref.Addr2_in where (surehit.dbo.Address_Xref.always_allow <> 'y' and surehit.dbo.Address_Xref.always_allow <> 'Y') or surehit.dbo.Address_Xref.always_allow is null"
'        x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20130614 - end comment out

End Function
Function Address_hit_Address_Xref_table_import(str85_Addr1, str85_Addr2, x)
'20120128 - add function to update zp4_addr1 w/ Address_Xref table values.
    mainQry = "SELECT addr1_out, isnull(addr2_out,space(0)) from Address_Xref where Addr1_in = " & "'" & Trim(str85_Addr1) & "'" & " AND (Addr2_in = " & "'" & Trim(str85_Addr2) & "' or Addr2_in is null) and ((Always_allow <> 'Y' and Always_Allow <> 'y') or Always_allow is null)"
    x = ExecuteSQL(mainQry, rscol, rsmodal)
    If x = 1 Then
    
    '20130226 - if we see addr come in, that we want to mark as bad, and don't want to
    'have to acknowledge EVERY SINGLE TIME, we need an Address_No_Xref table
    'we'll follow same protocol as above, and if we've seen it, keep on truckin'.
    mainQry = "SELECT addr1_in, ltrim(rtrim(isnull(addr2_in,space(0)))) from Address_No_Xref where Addr1_in = " & "'" & Trim(str85_Addr1) & "'" & " AND (Addr2_in = " & "'" & Trim(str85_Addr2) & "' or Addr2_in is null) "
    x = ExecuteSQL(mainQry, rscol, rsmodal)
    If x = 1 Then
    'we dont have a match - either we do nothing, or we handle the next step in here.
        mainQry = "SELECT addr1_out, isnull(addr2_out,space(0)) from Address_Xref where Addr1_in = " & "'" & Trim(str85_Addr1) & "'" & " AND (Addr2_in = " & "'" & Trim(str85_Addr2) & "' or Addr2_in is null) and ((Always_allow = 'Y' or Always_Allow = 'y') or Always_allow is null)"
        x = ExecuteSQL(mainQry, rscol, rsmodal)
    Else
        'assigning the client code to global variable.
        str85_Addr1 = Trim(rscol(0, 0))
        str85_Addr2 = Trim(rscol(1, 0))
        strFA_Addr1 = Trim(rscol(0, 0))
        strFA_Addr2 = Trim(rscol(1, 0))
    'End If
    End If
    'end 20130226
    
    'we dont have a match - either we do nothing, or we handle the next step in here.
        'mainQry = "SELECT addr1_out, isnull(addr2_out,space(0)) from Address_Xref where Addr1_in = " & "'" & Trim(str85_Addr1) & "'" & " AND (Addr2_in = " & "'" & Trim(str85_Addr2) & "' or Addr2_in is null) and ((Always_allow = 'Y' or Always_Allow = 'y') or Always_allow is null)"
        'x = ExecuteSQL(mainQry, rscol, rsmodal)
'Stop
    Else
    'assigning the client code to global variable.
    str85_Addr1 = Trim(rscol(0, 0))
    str85_Addr2 = Trim(rscol(1, 0))
    strFA_Addr1 = Trim(rscol(0, 0))
    strFA_Addr2 = Trim(rscol(1, 0))
    End If

End Function

Function Office_hit_Office_Xref_table()
'20120726 - add function to update zp4_addr1 w/ Address_Xref table values.

'these 2 take care of all office name x-ref
'        mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set [85_Last_Org] = surehit.dbo.Office_Xref.Office_out " & _
        "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers join surehit.dbo.Office_Xref " & _
        "on " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[85_LAST_ORG] = surehit.dbo.Office_Xref.Office_in where (surehit.dbo.Office_Xref.always_allow <> 'y' and surehit.dbo.Office_Xref.always_allow <> 'Y') or surehit.dbo.Office_Xref.always_allow is null"
        mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set [85_Last_Org] = surehit.dbo.Office_Xref.Office_out " & _
        "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers join surehit.dbo.Office_Xref " & _
        "on " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[85_LAST_ORG] = surehit.dbo.Office_Xref.Office_in where " & _
        "((surehit.dbo.Office_Xref.always_allow <> 'y' and " & _
        "surehit.dbo.Office_Xref.always_allow <> 'Y') or " & _
        "surehit.dbo.Office_Xref.always_allow is null) and " & _
        "surehit.dbo.Office_Xref.NPI is null "
         
        x = ExecuteSQL2(mainQry, spErr, sqlRow)
        
        '20130717
        mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set [FA_Last_Org] = surehit.dbo.Office_Xref.Office_out " & _
        "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers join surehit.dbo.Office_Xref " & _
        "on " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[FA_LAST_ORG] = surehit.dbo.Office_Xref.Office_in where " & _
        "((surehit.dbo.Office_Xref.always_allow <> 'y' and " & _
        "surehit.dbo.Office_Xref.always_allow <> 'Y') or " & _
        "surehit.dbo.Office_Xref.always_allow is null) and " & _
        "surehit.dbo.Office_Xref.NPI is null "
        
        x = ExecuteSQL2(mainQry, spErr, sqlRow)

'these 2 take care of where we have an NPI
        mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set [85_Last_Org] = surehit.dbo.Office_Xref.Office_out " & _
        "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers join surehit.dbo.Office_Xref " & _
        "on " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[85_LAST_ORG] = surehit.dbo.Office_Xref.Office_in " & _
        "and " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[NPI] = surehit.dbo.Office_Xref.NPI where " & _
        "((surehit.dbo.Office_Xref.always_allow <> 'y' and " & _
        "surehit.dbo.Office_Xref.always_allow <> 'Y') or " & _
        "surehit.dbo.Office_Xref.always_allow is null) and " & _
        "surehit.dbo.Office_Xref.NPI is not null "
         
        x = ExecuteSQL2(mainQry, spErr, sqlRow)

        mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set [FA_Last_Org] = surehit.dbo.Office_Xref.Office_out " & _
        "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers join surehit.dbo.Office_Xref " & _
        "on " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[FA_LAST_ORG] = surehit.dbo.Office_Xref.Office_in " & _
        "and " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[NPI] = surehit.dbo.Office_Xref.NPI where " & _
        "((surehit.dbo.Office_Xref.always_allow <> 'y' and " & _
        "surehit.dbo.Office_Xref.always_allow <> 'Y') or " & _
        "surehit.dbo.Office_Xref.always_allow is null) and " & _
        "surehit.dbo.Office_Xref.NPI is not null "
        
        x = ExecuteSQL2(mainQry, spErr, sqlRow)
End Function
Function Office_hit_Office_Xref_table_import(str85_Last_org, x)
'20120208 - check to see if we have an x-ref for a too long office on import
    mainQry = "SELECT isnull(office_out,space(0)) from Office_Xref where Office_in = " & "'" & Trim(str85_Last_org) & "'" & " and ((Always_allow <> 'Y' and Always_Allow <> 'y') or Always_allow is null)"
    x = ExecuteSQL(mainQry, rscol, rsmodal)
    If x = 1 Then
    'we dont have a match - either we do nothing, or we handle the next step in here.
        mainQry = "SELECT isnull(office_out,space(0)) from Office_Xref where Office_in = " & "'" & Trim(str85_Last_org) & "'" & " and ((Always_allow <> 'Y' and Always_Allow <> 'y') or Always_allow is null)"
        x = ExecuteSQL(mainQry, rscol, rsmodal)
    Else
    
        str85_Last_org = Trim(rscol(0, 0))
    End If
        'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set [85_Last_Org] = surehit.dbo.Office_Xref.Office_out " & _
        "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers join surehit.dbo.Office_Xref " & _
        "on " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[85_LAST_ORG] = surehit.dbo.Office_Xref.Office_in where (surehit.dbo.Office_Xref.always_allow <> 'y' and surehit.dbo.Office_Xref.always_allow <> 'Y') or surehit.dbo.Office_Xref.always_allow is null"
        'x = ExecuteSQL2(mainQry, spErr, sqlRow)


End Function

Function Address_DPV_Count()

        mainQry = "select count(sub_entity_code) from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where zp4_dpvconfirm='D'"
        x = ExecuteSQL(mainQry, rscol, rsmodal)
        strTemp = strTemp & "confirm_d='" & Trim(rscol(0, 0)) & "',"
        mainQry = "select count(sub_entity_code) from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where zp4_dpvconfirm='N'"
        x = ExecuteSQL(mainQry, rscol, rsmodal)
        strTemp = strTemp & "confirm_n='" & Trim(rscol(0, 0)) & "',"
        mainQry = "select count(sub_entity_code) from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where zp4_dpvconfirm='S'"
        x = ExecuteSQL(mainQry, rscol, rsmodal)
        strTemp = strTemp & "confirm_s='" & Trim(rscol(0, 0)) & "',"
        mainQry = "select count(sub_entity_code) from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where zp4_dpvconfirm='Y'"
        x = ExecuteSQL(mainQry, rscol, rsmodal)
        strTemp = strTemp & "confirm_y='" & Trim(rscol(0, 0)) & "',"
        mainQry = "select count(sub_entity_code) from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where zp4_dpvconfirm is null OR zp4_dpvconfirm='' OR zp4_dpvconfirm=' '"
        x = ExecuteSQL(mainQry, rscol, rsmodal)
        strTemp = strTemp & "confirm_no='" & Trim(rscol(0, 0)) & "'"
        'x = UpdateReporter(strTemp)
        '20120530
        'Dim sendQry As String
    
    sendQry = "UPDATE Process_Report SET " & strTemp & " WHERE in_file='" & inputFile & _
        "' AND client_code='" & STRCLIENT_CODE & "'"
    shConn.Execute (sendQry)
        'end 20120530
        frmMain.txtInput.Visible = False
        DoEvents
        Screen.MousePointer = vbDefault
        'x = ShortDelay()
        Screen.MousePointer = vbHourglass
        
End Function

Function Blank_85_Addr_where_85_is_FA_and_Billing_is_3()
     'djs - 20130115 - we need to allow it for VBA b/c of both addr and both keys.
     'changed: --- If flgClientBilling = "3" then --- to what it is now.
     'DJS - 20090915 - decided to comment this out, and move to secondary, to avoid error issues.
     'DJS - 20090901 - this wipes the 85 address (the one on the right for bill=3 clients
     'where the location and billing are the same.
     'only 1 issue arose, and that is how to avoid making these not be caught by the
     'possible errors screen...  Maybe do this in secondary?
     
     '20130715 - make it say " and flgClient_Export_Format <> "WLT"  "
     If flgClientBilling = "3" And flgClient_Export_Format <> "VBA" And flgClient_Export_Format <> "WLT" Then
     mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_edi_providers SET [85_Addr1]=NULL, " & _
     "[85_Addr2]=NULL, [85_City]=NULL, [85_State]=NULL, [85_ZIP]=NULL, [85_Country]=NULL, " & _
     "ZP4_Addr1 = NULL, ZP4_City = NULL, ZP4_State = NULL, ZP4_Zip = NULL, ZP4_Zip4 = NULL, ZP4_County = Null, " & _
     "ZP4_leftovers = NULL, ZP4_DPVConfirm = NULL, ZP4_Addr2 = Null " & _
     "where ZP4_Addr1 = ZP4_Addr1_FA"
     x = ExecuteSQL2(mainQry, spErr, sqlRow)
     End If
     'end djs - 20090901
     'end djs - 20090915

End Function
Function FA_85_same_if_missing()
'20130715 - if we are missing a set 85 or FA, populate with the other
If flgClient_Export_Format = "WLT" Then
SQL = "Update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
      "set ZP4_Zip4 = ZP4_Zip4_FA " & _
      "Where ZP4_Addr1 = ZP4_Addr1_FA " & _
      "and len(ZP4_Zip4_FA) = 4" & _
      "and len(ZP4_Zip4) = 0 or zp4_zip4_fa is null"
x = ExecuteSQL(SQL, rscol, rsmodal)
End If
'20130715 - end
End Function
Function Address_update_where_Same()

'DJS - 20090813 - Adding the Zip4 to the billing and location where the addrs are the same
SQL = "Update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
      "set ZP4_Zip4_FA = ZP4_Zip4 " & _
      "Where ZP4_Addr1 = ZP4_Addr1_FA " & _
      "and len(ZP4_Zip4) = 4" & _
      "and len(ZP4_Zip4_FA) = 0 or zp4_zip4_fa is null"
x = ExecuteSQL(SQL, rscol, rsmodal)

SQL = "Update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
      "set ZP4_Zip4 = ZP4_Zip4_FA " & _
      "Where ZP4_Addr1 = ZP4_Addr1_FA " & _
      "and len(ZP4_Zip4_FA) = 4" & _
      "and len(ZP4_Zip4) = 0 or zp4_zip4_fa is null"
x = ExecuteSQL(SQL, rscol, rsmodal)
'DJS - 20090813 - done adding zip4 to billing and location where they are the same.

End Function
