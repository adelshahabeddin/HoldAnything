Attribute VB_Name = "mod_Outbound_EDI_Providers_manipulation"
Function Check_for_unmatched_PPOs_again() As Integer
'joels help, above "as integer" and set function name = 0, then
'if errs, then function name gets assigned to 1.
Check_for_unmatched_PPOs_again = 0

        mainQry = "Select count(a.PPO_Code) FROM " & STRCLIENT_CODE & ".dbo.Outbound_EDI_Providers a LEFT JOIN SUREHIT.dbo.PPO_Xref x ON a.PPO_Code = x.Inbound_PPO_Code " & _
            "AND a.Client_Code = x.Client_Code " & _
            "WHERE LEN(a.PPO_Code) > 0 AND x.Inbound_PPO_Code IS NULL "
        x = ExecuteSQL(mainQry, rscol, rsmodal)
        If Trim(rscol(0, 0)) = 0 Then
            Call UpdatePPOAcronym
            'If Len(spErr) > 0 Then GoTo SP_SQL_Error
            If Len(spErr) > 0 Then Check_for_unmatched_PPOs_again = 1
            
            x = Step_Complete(10, "PPO Acronyms Updated (none unmatched)")
            x = UpdateReporter("ppo='Matched'")
        Else
            Screen.MousePointer = vbDefault
            frmPPO.Show 1
            'If flgAbort <> "N" Then GoTo Aborted
            Screen.MousePointer = vbHourglass
            Call UpdatePPOAcronym
            'If Len(spErr) > 0 Then GoTo SP_SQL_Error
            If Len(spErr) > 0 Then Check_for_unmatched_PPOs_again = 2
            x = Step_Complete(10, "PPO Acronyms Updated (" & cntPPO & " PPOs inserted)")
            x = UpdateReporter("ppo='" & cntPPO & " added'")
        End If
        DoEvents
        Screen.MousePointer = vbDefault
        'x = ShortDelay()
        Screen.MousePointer = vbHourglass

End Function
Function Compare_and_update_Client2_Luminx()

SQL = "UPDATE a set match_net=1 " & _
      "From " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers a where " & _
      "not exists( " & _
      "Select * from " & _
      "" & STRCLIENT_CODE & ".dbo.EDI_Networks b where a.BLI_ID = b.BLI_ID and a.PPO_Code = b.PPO_Code and a.Termination_Date = b.Termination_Date " & _
      "and a.Effective_Date = b.Effective_Date AND isnull(insert_type,space(0))<> 'Not_Sent') AND isnull(CheckExternal,space(0)) <> 'Not_Sent') "
x = ExecuteSQL2(SQL, spErr, sqlRow)

SQL = "UPDATE s SET s.match_date=n.add_date, s.match_file=n.in_file " & _
      "From " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers s JOIN " & STRCLIENT_CODE & ".dbo.EDI_Networks n ON " & _
      "s.bli_id = n.bli_id And s.PPO_Code = n.PPO_Code And s.Termination_Date = n.Termination_Date And s.Effective_Date = n.Effective_Date "
      'x = ExecuteSQL(SQL, rscol, rsmodal)
      x = ExecuteSQL2(SQL, spErr, sqlRow)
SQL = "UPDATE s SET match_net=2 from (" & STRCLIENT_CODE & ".dbo.edi_networks n join " & STRCLIENT_CODE & ".dbo.edi_providers p on n.bli_id=p.bli_id) " & _
      "Join " & STRCLIENT_CODE & ".dbo.secondary_edi_providers s ON " & _
      "s.bli_id = n.bli_id And s.PPO_Code = n.PPO_Code " & _
      "Where IsNull(s.NPI, Space(0)) <> IsNull(p.NPI, Space(0)) And IsNull(match_net, 0) <> 1 And Len(IsNull(s.NPI, Space(0))) > 0 "
      x = ExecuteSQL2(SQL, spErr, sqlRow)

SQL = "UPDATE p SET p.NPI=s.NPI, NPI_date=getdate() from (" & STRCLIENT_CODE & ".dbo.edi_networks n join " & STRCLIENT_CODE & ".dbo.edi_providers p on n.bli_id=p.bli_id) " & _
      "Join " & STRCLIENT_CODE & ".dbo.secondary_edi_providers s ON " & _
      "s.bli_id = n.bli_id And s.PPO_Code = n.PPO_Code " & _
      "Where IsNull(s.NPI, Space(0)) <> IsNull(p.NPI, Space(0)) And Len(IsNull(s.NPI, Space(0))) > 0 "
      x = ExecuteSQL2(SQL, spErr, sqlRow)

SQL = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Outbound_EDI_Providers ( Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], " & _
"[85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], [82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, " & _
"FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, ZP4_Errors, " & _
"BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA,ZP4_DPVConfirm_FA, ZP4_Errors_FA, PRV_Degree, Client_Code, In_file,Tel_Number,Fax_number, " & _
"pricing, panel,sched,dtype,drate,contract,contract2,contract_style,Pay_To,NPI,Release_Flag,Lookup_Result, [82_NPI], [85_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
"SELECT a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, " & _
"a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.[85_Entity_ID_Code], " & _
"a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], upper(a.[85_Addr1]), " & _
"UPPER(a.[85_Addr2]), UPPER(a.[85_City]), UPPER(a.[85_State]), a.[85_Zip], UPPER(a.[85_Country]), a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], " & _
"a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.Spec_Code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, " & _
"a.Effective_Date, a.Termination_Date, a.PPO_Code, a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, UPPER(a.FA_Addr1), " & _
"UPPER(a.FA_Addr2), UPPER(a.FA_City), UPPER(a.FA_State), a.FA_Zip, UPPER(a.FA_Country), a.Pos, UPPER(a.ZP4_Addr1), UPPER(a.ZP4_City), UPPER(a.ZP4_State), " & _
"a.ZP4_Zip, a.ZP4_Zip4, UPPER(a.ZP4_County), UPPER(a.ZP4_leftovers), a.ZP4_DPVConfirm, UPPER(a.ZP4_Addr2), a.ZP4_Errors, a.BLI_Key, UPPER(a.ZP4_Addr1_FA), UPPER(a.ZP4_City_FA), " & _
"UPPER(a.ZP4_State_FA), a.ZP4_Zip_FA, a.ZP4_Zip4_FA, UPPER(a.ZP4_County_FA), " & _
"a.ZP4_leftovers_FA , a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA, a.PRV_Degree, a.Client_Code, a.In_file,a.Tel_Number,a.Fax_Number, " & _
"a.pricing , a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, Pay_To, Left(a.NPI, 10), a.Release_Flag, a.Lookup_Result, a.[82_NPI], a.[85_NPI], a.LMX_Tax_Type, a.Office_Sent, a.REF_D9 " & _
"From " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers a where isnull(match_net,0) IN(1,2)"
x = ExecuteSQL2(SQL, spErr, sqlRow)

SQL = "Update b Set b.[BLI_ID] = a.BLI_Key_out from SureHit.dbo.Client_TIN_Switch a, " & STRCLIENT_CODE & ".dbo.OutBound_EDI_Providers b where a.Client_Code=b.Client_Code and a.TIN_in = [85_SSN_TIN] " & _
      "AND a.BLI_Key_out is not null AND a.BLI_Key_out <> '''' AND a.BLI_Key_out <>'' '' "
x = ExecuteSQL2(SQL, spErr, sqlRow)

SQL = "Update b Set b.[BLI_ID] = a.BLI_Key_out from SureHit.dbo.Client_TIN_Switch a, " & STRCLIENT_CODE & ".dbo.InBound_EDI_Providers b where a.Client_Code=b.Client_Code and a.TIN_in = [85_SSN_TIN] " & _
      "AND a.BLI_Key_out is not null AND a.BLI_Key_out <> '''' AND a.BLI_Key_out <>'' '' "
x = ExecuteSQL2(SQL, spErr, sqlRow)

SQL = "INSERT INTO  " & STRCLIENT_CODE & ".dbo.EDI_Networks ( BLI_ID, PPO_Code, Termination_Date, Effective_Date, BLI_Key, In_File, Insert_Type) " & _
      "SELECT BLI_ID, PPO_Code, Termination_Date, Effective_Date, Min(BLI_Key), In_File, CheckExternal FROM " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers a where " & _
      "match_net=1 AND BLI_ID NOT LIKE '%BLIerror%' " & _
      "GROUP BY BLI_ID, PPO_Code, Termination_Date, Effective_Date, In_File, CheckExternal "
x = ExecuteSQL2(SQL, spErr, sqlRow)

SQL = "INSERT INTO " & STRCLIENT_CODE & ".dbo.EDI_Providers ( [85_Last_Org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], " & _
"[85_SSN_TIN], [85_Addr1],[85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], [BLI_ID], [82_Last_Org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], [Spec_code], [Medicare_Number], [Medicaid_Number], UPIN_Number, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_ZIP, FA_Country, " & _
"Zp4_Addr1, ZP4_City, Zp4_State, Zp4_Zip, Zp4_Zip4, Zp4_leftovers, Zp4_DPVConfirm, Zp4_Addr2, Zp4_Errors, Zp4_Addr1_FA, Zp4_City_FA, Zp4_State_FA, Zp4_Zip_FA, Zp4_Zip4_FA, Zp4_leftovers_FA, Zp4_DPVConfirm_FA, Zp4_Errors_FA, In_File,Tel_Number,Fax_Number, PRV_Degree,BLI_Last_Org,NPI,NPI_date) " & _
"SELECT a.[85_Last_org], a.[85_First], a.[85_Middle], " & _
"a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], a.BLI_ID, " & _
"a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.Spec_Code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, " & _
"a.FA_City, a.FA_State, a.FA_Zip, a.FA_Country, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, " & _
"a.ZP4_Errors, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, " & _
"a.ZP4_Errors_FA,a.In_File,a.Tel_Number,a.Fax_Number, a.PRV_Degree,a.BLI_Last_Org, CASE WHEN len(isnull(a.NPI,space(0)))=0 THEN NULL ELSE a.NPI END, " & _
"CASE WHEN len(isnull(a.NPI,space(0)))=0 THEN NULL ELSE getdate() END " & _
"From " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers a " & _
"Where IsNull(match_prv, 0) = 1 "
x = ExecuteSQL2(SQL, spErr, sqlRow)

SQL = "update " & STRCLIENT_CODE & ".dbo.edi_providers set TIN_flag=1 " & _
      "where bli_id in " & _
      "(select min(bli_id) from " & STRCLIENT_CODE & ".dbo.edi_providers " & _
      "group by [85_ssn_tin] " & _
      "having sum(cast(isnull(tin_flag,0) as int))=0) "
x = ExecuteSQL2(SQL, spErr, sqlRow)

SQL = "update p set p.NPI=s.NPI, NPI_date=getdate() from " & STRCLIENT_CODE & ".dbo.edi_providers p join " & STRCLIENT_CODE & ".dbo.secondary_edi_providers s ON " & _
      "s.bli_id=p.bli_id where isnull(s.NPI,space(0)) <> isnull(p.NPI,space(0))  AND len(isnull(s.NPI,space(0)))>0 "
x = ExecuteSQL(SQL, rscol, rsmodal)
'******


End Function
