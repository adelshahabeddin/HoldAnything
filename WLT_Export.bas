Attribute VB_Name = "WLT_Export"
Function Export_WLT_FAC()
'20210816 - export of FAC only file
Dim objFS
Dim fs As New FileSystemObject
Dim rsfiles As New ADODB.Recordset

End Function
Function Export_WLT()
Dim objFS
Dim fs As New FileSystemObject
Dim rsfiles As New ADODB.Recordset
    'Dim strExport As String
'Public shConn As New ADODB.Connection
'Public rsFiles As New ADODB.Recordset

'20210629
If UCase(flgWLTNameAsOffice) = "Y" Then
'REPLACE(REPLACE(REPLACE(@TestString,' ',' %'),'% ',''),'%','')
SQL = "update " & STRCLIENT_CODE & ".dbo.WLT1 " & _
      "set [FAC_Name] = [first name] + ' ' + [middle init] + ' ' + [last name] + ' ' + [suffix] + ' ' + [degree] " & _
      "where len(ltrim(rtrim([first name]))) > 0 " & _
      " "
x = ExecuteSQL2(SQL, spErr, sqlRow)
      
SQL = "update " & STRCLIENT_CODE & ".dbo.WLT1 " & _
      "set [FAC_Name] = REPLACE(REPLACE(REPLACE([FAC_Name],' ',' %'),'% ',''),'%','') "
x = ExecuteSQL2(SQL, spErr, sqlRow)
      
      
End If
'20210629 - end

'20190911 - dedup WLT1
'20241017 - adding Vault to the client selection
If UCase(STRCLIENT_CODE) = "UNITEDAG" Or UCase(STRCLIENT_CODE) = "INDECS" Or UCase(STRCLIENT_CODE) = "VAULT" Then
'Dim SQL As String

SQL = "truncate table " & STRCLIENT_CODE & ".dbo.WLT1_deduped "
x = ExecuteSQL2(SQL, spErr, sqlRow)

SQL = "INSERT INTO " & STRCLIENT_CODE & ".dbo.WLT1_deduped " & _
            "Select * FROM " & STRCLIENT_CODE & ".dbo.WLT1 "
            x = ExecuteSQL2(SQL, spErr, sqlRow)

            '20131115
                If spErr Like "*Duplicate key was ignored*" Then
                spErr = ""
                End If

SQL = "truncate table " & STRCLIENT_CODE & ".dbo.WLT1 "
x = ExecuteSQL2(SQL, spErr, sqlRow)

SQL = "INSERT INTO " & STRCLIENT_CODE & ".dbo.WLT1 " & _
            "Select * FROM " & STRCLIENT_CODE & ".dbo.WLT1_deduped "
            x = ExecuteSQL2(SQL, spErr, sqlRow)

End If
'20190911 - end dedup

'20190910
If UCase(flgUse_BLI_Key_Xref) = "Y" And UCase(STRCLIENT_CODE) = "UNITEDAG" Then
mainQry = "update " & STRCLIENT_CODE & ".dbo.edi_providers SET bli_key = x.ident from " & _
      "" & STRCLIENT_CODE & ".dbo.edi_providers join " & STRCLIENT_CODE & ".dbo.bli_key_xref x  " & _
      "on " & STRCLIENT_CODE & ".dbo.edi_providers.bli_id = x.bli_id " & _
      "and " & STRCLIENT_CODE & ".dbo.edi_providers.in_file = '" & inputFile & "' "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
End If
'20190910 - end

'20190530
SQL = "Select count([Prov Id]) FROM " & STRCLIENT_CODE & ".dbo.WLT1"
       x = ExecuteSQL(SQL, rscol, rsmodal)
       cntOutbound = Trim(rscol(0, 0))
'20190530 - end
       
'20161025
'20160607 20160511 - lets import into our Export_History table first
strinfile = inputFile


'20190530 - bli_key_xref logic
'20190124 - get our x-ref'd code
            If UCase(flgUse_BLI_Key_Xref) = "Y" Then
            
'            If flgPrePend_PRV = "BLUE_" Then
            
'            mainQry = " update " & STRCLIENT_CODE & ".dbo.Luminx1 set [Prov ID] = " & STRCLIENT_CODE & ".dbo.BLI_Key_Xref_BLUE.ident, " & _
'            "  " & _
'            " from " & _
'            " " & STRCLIENT_CODE & ".dbo.Luminx1 join " & STRCLIENT_CODE & ".dbo.BLI_Key_Xref_Blue on (" & STRCLIENT_CODE & ".dbo.Luminx1.[Prov ID] = " & STRCLIENT_CODE & ".dbo.BLI_Key_Xref_Blue.BLI_ID) "
'            x = ExecuteSQL2(mainQry, spErr, sqlRow)
            
'            Else
            
            '20120315 - we wont do this because we are assigning the value from outbound, but we will need to put the 0's on it below.
            '20241015 - lets add <> Vault, and make our own Vault entry:
            If UCase(STRCLIENT_CODE) <> "INDECS" And UCase(STRCLIENT_CODE) <> "VAULT" Then
                mainQry = " update " & STRCLIENT_CODE & ".dbo.wlt1 set [Prov ID] = " & STRCLIENT_CODE & ".dbo.BLI_Key_Xref.ident, " & _
                " [client id] = " & STRCLIENT_CODE & ".dbo.BLI_Key_Xref.sub_tin " & _
                " from " & _
                " " & STRCLIENT_CODE & ".dbo.WLT1 join " & STRCLIENT_CODE & ".dbo.BLI_Key_Xref on (" & STRCLIENT_CODE & ".dbo.WLT1.[Prov ID] = " & STRCLIENT_CODE & ".dbo.BLI_Key_Xref.BLI_ID) "
                x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If
            
            '20241015 - need to use the tin, npi, office key, and 25 byte key for assignment:
            If UCase(STRCLIENT_CODE) = "XVAULT" Then
        mainQry = "update a set [Prov ID] = x.ident from " & STRCLIENT_CODE & ".dbo.WLT1 a " & _
                  "join " & STRCLIENT_CODE & ".dbo.BLI_Key_Xref x on a.[Prov ID] = x.bli_id "
          '"Where a.BLI_Key = (Select max(BLI_Key) from " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers  b where a.BLI_ID = b.BLI_ID "
          
        If flgNewRecsWithDifferentTinGetIdentityKey = "Y" Then
            mainQry = mainQry + " and a.[TIN] = x.[85_SSN_TIN] "
        End If

        '20220329 - set a flag and add it for both:
        If UCase(flgExportBothNPIs) = "Y" Then
           ' If flgNewRecsWithDifferentNPIGetIdentityKey = "Y" Then
           '     mainQry = mainQry + " and a.[NPI] = x.[NPI] and a.[85_NPI] = x.[NPI] "
           ' End If
        Else
            If flgNewRecsWithDifferentNPIGetIdentityKey = "Y" Then
                mainQry = mainQry + " and a.[NPI] = x.[NPI] "
            End If
        End If
        If flgNewRecsWithDifferentOfficeGetIdentityKey = "Y" Then
            mainQry = mainQry + " and a.[BLI_Office_Key] = x.[BLI_Office_Key] "
        End If
            '20201020 - we need to get by the earliest ident.
            'That way if we are not forced to match on a certain field, we'll get the earliest record that meets the criteria
        mainQry = mainQry + " and x.ident = ( select min (x.ident) from " & STRCLIENT_CODE & ".dbo.BLI_Key_Xref x where a.bli_id = x.bli_id "
        
        If flgNewRecsWithDifferentTinGetIdentityKey = "Y" Then
            mainQry = mainQry + " and a.[TIN] = x.[85_SSN_TIN] "
        End If
        
        '20220329 - set a flag and add it for both:
        If UCase(flgExportBothNPIs) = "Y" Then
            'If flgNewRecsWithDifferentNPIGetIdentityKey = "Y" Then
            '    mainQry = mainQry + " and a.[82_NPI] = x.[NPI2] and a.[85_NPI] = x.[NPI] "
            'End If
        Else
            If flgNewRecsWithDifferentNPIGetIdentityKey = "Y" Then
                mainQry = mainQry + " and a.[NPI] = x.[NPI] "
            End If
        End If
        If flgNewRecsWithDifferentOfficeGetIdentityKey = "Y" Then
            mainQry = mainQry + " and a.[BLI_Office_Key] = x.[BLI_Office_Key] ) "
        End If
        
        '20210909
        If flgNewRecsWithDifferentOfficeGetIdentityKey <> "Y" Then
            mainQry = mainQry + " ) "
        End If
        '20210909
        x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If
            '20241015 - end
'            End If
            '20190124 - added right 8 to the next line
            'strkeyidentity = Right("00000000" & strkeyidentity, 8)
            'Stop
            
            '20210318 - we want Indecs to export with 9 numbers
            '20240918 - Adding Vault
            If UCase(STRCLIENT_CODE) = "INDECS" Or UCase(STRCLIENT_CODE) = "VAULT" Then
                mainQry = " update " & STRCLIENT_CODE & ".dbo.WLT1 set [Prov ID] = 'BLI' + right('000000000' + [Prov ID],9) where len([Prov ID]) < 10"
                x = ExecuteSQL2(mainQry, spErr, sqlRow)
            Else
            mainQry = " update " & STRCLIENT_CODE & ".dbo.WLT1 set [Prov ID] = 'BLI' + right('00000000' + [Prov ID],8) where len([Prov ID]) < 9"
                'mainQry = " update " & STRCLIENT_CODE & ".dbo.Eldorado1 set [Prov ID] = 'BLI' + [Prov ID] "
                x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If
            End If
'20190124 - end getting our x-ref'd code


'20190530 - end bli_key_xref

'20200507 - UnitedAg Portal BLI_ID logic
'lets do the key here
'20200506 - begin UnitedAg UAG_Portal_NPI_TIN_Addr logic
Dim rsUnitedAgPortal As New ADODB.Recordset
If UCase(STRCLIENT_CODE) = "UNITEDAG" Then
        SQL = "SELECT [Client_Code], isnull([Bill_Tin],space(0)), isnull([Bill_NPI],space(0)), isnull([Bill_Name],space(0)), " & _
        "isnull([In_Addr1],space(0)), isnull([In_Addr2],space(0)), isnull([In_City],space(0)),isnull([In_State],space(0)), isnull([In_Zip],space(0)), " & _
        "isnull([Out_Addr1],space(0)), isnull([Out_Addr2],space(0)), isnull([Out_City],space(0)),isnull([Out_State],space(0)), isnull([Out_Zip],space(0)), " & _
        "isnull([BLI_Key],space(0)) " & _
        "FROM " & STRCLIENT_CODE & ".dbo.UAG_Portal_NPI_TIN_Addr WHERE client_code = '" & STRCLIENT_CODE & "'"
    
    If rsUnitedAgPortal.State = 1 Then rsOverwrite.Close

    rsUnitedAgPortal.Open SQL, shConn, adOpenStatic, adLockOptimistic

    While Not rsUnitedAgPortal.EOF
    
        SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.WLT1 SET "
        
'start of our fields to be updated
'we will have to do BLIKey at the end, after the key is created
       Select Case strXX
            Case "New_Key"
                If Len(rsUnitedAgPortal(14)) > 0 Then
                'what NPI? - do we do [82_NPI] also?
                    'SQLupdate = SQLupdate & " and [85_Last_Org] = '" & rsUnitedAgPortal(3) & "' "
                    sqlupdate = " [Prov ID] = '" & rsUnitedAgPortal(14) & "' "
                'Else
                '    If Len(rsUnitedAgPortal(3)) > 0 And Len(SQLwhere) = 0 Then
                '        SQLwhere = SQL & " where [85_Last_org] = '" & rsUnitedAgPortal(3) & "' "
                '    End If
                End If
            Case Else
                'bla = bla
        End Select
'start of our where clause
        Select Case Len(rsUnitedAgPortal(1))
            Case Is > 0
                If Len(rsUnitedAgPortal(1)) > 0 Then 'And Len(rsUnitedAgPortal(2)) > 0 Then
                'what NPI? - do we do [82_NPI] also?
                    'SQLWhere = SQL & " where [85_SSN_TIN] = '" & rsUnitedAgPortal(1) & "' " '  And [85_NPI] = " '" & rsUnitedAgPortal(2) & "' "
                    sqlwhere = " where [85_SSN_TIN] = '" & rsUnitedAgPortal(1) & "' " '  And [85_NPI] = " '" & rsUnitedAgPortal(2) & "' "
                'ElseIf Len(rsUnitedAgPortal(1)) > 0 And Len(rsUnitedAgPortal(2)) = 0 Then
                '        SQLWhere = SQL & " where [85_SSN_TIN] = '" & rsUnitedAgPortal(1) & "' "
                '    'End If
                'ElseIf Len(rsUnitedAgPortal(1)) = 0 And Len(rsUnitedAgPortal(2)) < 0 Then
                '        SQLWhere = SQL & " where [85_NPI] = '" & rsUnitedAgPortal(2) & "' "
                    'End If
                End If
            Case Else
                'bla = bla
        End Select
        
       'npi start
        Select Case Len(rsUnitedAgPortal(2))
            Case Is > 0
                If Len(rsUnitedAgPortal(2)) > 0 And Len(sqlwhere) > 0 Then  'And Len(rsUnitedAgPortal(2)) > 0 Then
                'what NPI? - do we do [82_NPI] also?
                    'SQLWhere = SQL & " where [85_SSN_TIN] = '" & rsUnitedAgPortal(1) & "' " And [85_NPI] = " '" & rsUnitedAgPortal(2) & "' "
                    sqlwhere = sqlwhere & " And [85_NPI] = " '" & rsUnitedAgPortal(2) & "' "
                
                'ElseIf Len(rsUnitedAgPortal(2)) > 0 And Len(rsUnitedAgPortal(2)) = 0 Then
                    ElseIf Len(rsUnitedAgPortal(2)) > 0 And Len(sqlwhere) = 0 Then
                    
                        sqlwhere = " where [85_NPI] = '" & rsUnitedAgPortal(2) & "' "
                    'End If
                'ElseIf Len(rsUnitedAgPortal(1)) = 0 And Len(rsUnitedAgPortal(2)) < 0 Then
                 '       SQLwhere = SQL & " where [85_NPI] = '" & rsUnitedAgPortal(2) & "' "
                    'End If
                End If
            Case Else
                'bla = bla
        End Select
       'npi end
        
       Select Case Len(rsUnitedAgPortal(3))
            Case Is > 0
                If Len(rsUnitedAgPortal(3)) > 0 And Len(sqlwhere) > 0 Then
                'what NPI? - do we do [82_NPI] also?
                    sqlwhere = sqlwhere & " and [Bill Name] = '" & rsUnitedAgPortal(3) & "' "
                ElseIf Len(rsUnitedAgPortal(3)) > 0 And Len(sqlwhere) = 0 Then
                        sqlwhere = SQL & " where [Bill Name] = '" & rsUnitedAgPortal(3) & "' "
                    'End If
                End If
            Case Else
                'bla = bla
        End Select
        
       Select Case Len(rsUnitedAgPortal(4))
            Case Is > 0
                If Len(rsUnitedAgPortal(4)) > 0 And Len(sqlwhere) > 0 Then
                'what NPI? - do we do [82_NPI] also?
                    sqlwhere = sqlwhere & " and [Bill Addr1] = '" & rsUnitedAgPortal(4) & "' "
                ElseIf Len(rsUnitedAgPortal(4)) > 0 And Len(sqlwhere) = 0 Then
                        sqlwhere = sqlwhere & " where [Bill Addr1] = '" & rsUnitedAgPortal(4) & "' "
                    'end If
                End If
            Case Else
                'bla = bla
        End Select
        
       Select Case Len(rsUnitedAgPortal(5))
            Case Is > 0
                If Len(rsUnitedAgPortal(5)) > 0 And Len(sqlwhere) > 0 Then
                'what NPI? - do we do [82_NPI] also?
                    sqlwhere = sqlwhere & " and [Bill Addr2] = '" & rsUnitedAgPortal(5) & "' "
                ElseIf Len(rsUnitedAgPortal(5)) > 0 And Len(sqlwhere) = 0 Then
                        sqlwhere = sqlwhere & " where [Bill Addr2] = '" & rsUnitedAgPortal(5) & "' "
                    'End If
                End If
            Case Else
                'bla = bla
        End Select
        
       Select Case Len(rsUnitedAgPortal(6))
            Case Is > 0
                If Len(rsUnitedAgPortal(6)) > 0 And Len(sqlwhere) > 0 Then
                'what NPI? - do we do [82_NPI] also?
                    sqlwhere = sqlwhere & " and [Bill City] = '" & rsUnitedAgPortal(6) & "' "
                ElseIf Len(rsUnitedAgPortal(6)) > 0 And Len(sqlwhere) = 0 Then
                        sqlwhere = sqlwhere & " where [Bill City] = '" & rsUnitedAgPortal(6) & "' "
                    'End If
                End If
            Case Else
                'bla = bla
        End Select
                
       Select Case Len(rsUnitedAgPortal(7))
            Case Is > 0
                If Len(rsUnitedAgPortal(7)) > 0 And Len(sqlwhere) > 0 Then
                'what NPI? - do we do [82_NPI] also?
                    sqlwhere = sqlwhere & " and [Bill State] = '" & rsUnitedAgPortal(7) & "' "
                ElseIf Len(rsUnitedAgPortal(7)) > 0 And Len(sqlwhere) = 0 Then
                        sqlwhere = sqlwhere & " where [Bill State] = '" & rsUnitedAgPortal(7) & "' "
                    'End If
                End If
            Case Else
                'bla = bla
        End Select
                
       Select Case Len(rsUnitedAgPortal(8))
            Case Is > 0
                If Len(rsUnitedAgPortal(8)) > 0 And Len(sqlwhere) > 0 Then
                'what NPI? - do we do [82_NPI] also?
                    sqlwhere = sqlwhere & " and left([Bill Zip],5) = '" & Left(rsUnitedAgPortal(8), 5) & "' "
                ElseIf Len(rsUnitedAgPortal(8)) > 0 And Len(sqlwhere) = 0 Then
                        sqlwhere = sqlwhere & " where left([Bill Zip],5) = '" & Left(rsUnitedAgPortal(8), 5) & "' "
                    'End If
                End If
            Case Else
                'bla = bla
        End Select
                
        '20200511 - we need to make sure we have a new key set...
        sqlwhere = sqlwhere & " and len(rsUnitedAgPortal(8)) > 0 "
        '20200511 - end
        
        'SQL
        SQL = SQL & sqlupdate & sqlwhere
        
        If Len(sqlwhere) > 0 And Len(sqlupdate) > 0 Then
        x = ExecuteSQL2(SQL, spErr, sqlRow)
        End If
        
        rsUnitedAgPortal.MoveNext
    Wend
    
End If
'20200506 - end UnitedAg UAG_Portal_NPI_TIN_Addr logic

'20200507 - End UnitedAg Portal BLI_ID logic

'20210708
'20241017 - adding Vault to the client selection
If UCase(STRCLIENT_CODE) = "INDECS" Or UCase(STRCLIENT_CODE) = "VAULT" Then
'Stop
End If
'20210708 - end

'20190904 - unitedAg - facility recs will never have the 2nd address populated if no name
If UCase(STRCLIENT_CODE) = "UNITEDAG" Then

            mainQry = " update " & STRCLIENT_CODE & ".dbo.WLT1 set [Bill Addr1] = '', [Bill Addr2] = '', [Bill City] = '', [Bill State] = '', [Bill Zip] = '' " & _
                      " where len(ltrim(rtrim([Last Name]))) = 0 "
            'mainQry = " update " & STRCLIENT_CODE & ".dbo.Eldorado1 set [Prov ID] = 'BLI' + [Prov ID] "
            x = ExecuteSQL2(mainQry, spErr, sqlRow)

            mainQry = " update " & STRCLIENT_CODE & ".dbo.WLT1 set [Bill Addr1] = Addr1, [Bill Addr2] = Addr2, [Bill City] = left(City,15), [Bill State] = State, [Bill Zip] = Zip " & _
                      " where len(ltrim(rtrim([Bill Name]))) > 0 and len(ltrim(rtrim([Bill Addr1]))) = 0 "
            'mainQry = " update " & STRCLIENT_CODE & ".dbo.Eldorado1 set [Prov ID] = 'BLI' + [Prov ID] "
            '20190911 - added check to make sure that we didnt already have a bill addr1....
            x = ExecuteSQL2(mainQry, spErr, sqlRow)
End If
'20190904 - end


'20220505 - we want to store the PTE_Type into Export_History when we go live with this too...
If flgWLTPTEType = "Y" Then
mainQry = "insert into " & STRCLIENT_CODE & ".[dbo].[Export_History]( " & _
          "Fac_Name,[Last Name],[First Name],[Middle Init],Suffix,Title,Degree,Addr1,Addr2,City,State,Zip,[Zip+4],County,Phone,Spec1,Spec2,Spec3,TIN,[1099s]," & _
          "[Prov Type],Status,[Off/Hos],Comment1,Input,Output,Medicare,[Prov Id],PPO,[Eff Date],[Trm Date],Pricing,[Procedure Panel],[Fee Schedule],[Dis Type]," & _
          "[Dis Rate],[PCP Status],[Referreal Status],[Witthold Type],[Witthoild Amt],[PPO ID],[Auto Exception],[OCN Matrix],[Client Id],[Bill Seq],[Bill Name]," & _
          "[Bill Addr1],[Bill Addr2],[Bill City],[Bill State],[Bill Zip],Location,Contract,[Contract Style],AKA,[HCRA NY],[HCRA NY Eff Date],[HCRA MA]," & _
          "[HCRA MA Eff Date],[MIsc13 (Contract part 2)],Pay_To,NPI,REF_D9,WLT_Suffix,WLT_Status,Fax,WLT_Sec_ID,WLT_Loc_Contact,WLT_Loc_Contact_Email," & _
          "WLT_Loc_Addr_Intl,WLT_Bill_Contact,WLT_Bill_Contact_Email,WLT_Bill_Phone,WLT_Fax_Phone,WLT_Bill_Addr_Intl1,WLT_Bill_To,WLT_W9_Req,WLT_W9_Rec," & _
          "WLT_Entity,WLT_Primary_ID_Frmt,WLT_Secondary_ID_Frmt,WLT_Remarks,WLT_State1_Lic,WLT_State1_Lic_Number,WLT_State1_Narc_Lic,WLT_State2_Lic," & _
          "WLT_State2_Lic_Number,WLT_State2_Narc_Lic,WLT_Fed_Narc, WLT_PTE_Type, In_file,Add_Date)" & _
          "Select Fac_Name,[Last Name],[First Name],[Middle Init],Suffix,Title,Degree,Addr1,Addr2,City,State,Zip,[Zip+4],County,Phone,Spec1,Spec2,Spec3,TIN,[1099s]," & _
          "[Prov Type],Status,[Off/Hos],Comment1,Input,Output,Medicare,[Prov Id],PPO,[Eff Date],[Trm Date],Pricing,[Procedure Panel],[Fee Schedule],[Dis Type]," & _
          "[Dis Rate],[PCP Status],[Referreal Status],[Witthold Type],[Witthoild Amt],[PPO ID],[Auto Exception],[OCN Matrix],[Client Id],[Bill Seq],[Bill Name]," & _
          "[Bill Addr1],[Bill Addr2],[Bill City],[Bill State],[Bill Zip],Location,Contract,[Contract Style],AKA,[HCRA NY],[HCRA NY Eff Date],[HCRA MA]," & _
          "[HCRA MA Eff Date],[MIsc13 (Contract part 2)],Pay_To,NPI,REF_D9,WLT_Suffix,WLT_Status,Fax,WLT_Sec_ID,WLT_Loc_Contact,WLT_Loc_Contact_Email," & _
          "WLT_Loc_Addr_Intl,WLT_Bill_Contact,WLT_Bill_Contact_Email,WLT_Bill_Phone,WLT_Fax_Phone,WLT_Bill_Addr_Intl1,WLT_Bill_To,WLT_W9_Req,WLT_W9_Rec," & _
          "WLT_Entity,WLT_Primary_ID_Frmt,WLT_Secondary_ID_Frmt,WLT_Remarks,WLT_State1_Lic,WLT_State1_Lic_Number,WLT_State1_Narc_Lic,WLT_State2_Lic," & _
          "WLT_State2_Lic_Number,WLT_State2_Narc_Lic,WLT_Fed_Narc, WLT_PTE_Type, '" & strinfile & "', getdate() " & _
          "from " & STRCLIENT_CODE & ".[dbo].WLT1 "
          
x = ExecuteSQL2(mainQry, spErr, sqlRow)
Else
mainQry = "insert into " & STRCLIENT_CODE & ".[dbo].[Export_History]( " & _
          "Fac_Name,[Last Name],[First Name],[Middle Init],Suffix,Title,Degree,Addr1,Addr2,City,State,Zip,[Zip+4],County,Phone,Spec1,Spec2,Spec3,TIN,[1099s]," & _
          "[Prov Type],Status,[Off/Hos],Comment1,Input,Output,Medicare,[Prov Id],PPO,[Eff Date],[Trm Date],Pricing,[Procedure Panel],[Fee Schedule],[Dis Type]," & _
          "[Dis Rate],[PCP Status],[Referreal Status],[Witthold Type],[Witthoild Amt],[PPO ID],[Auto Exception],[OCN Matrix],[Client Id],[Bill Seq],[Bill Name]," & _
          "[Bill Addr1],[Bill Addr2],[Bill City],[Bill State],[Bill Zip],Location,Contract,[Contract Style],AKA,[HCRA NY],[HCRA NY Eff Date],[HCRA MA]," & _
          "[HCRA MA Eff Date],[MIsc13 (Contract part 2)],Pay_To,NPI,REF_D9,WLT_Suffix,WLT_Status,Fax,WLT_Sec_ID,WLT_Loc_Contact,WLT_Loc_Contact_Email," & _
          "WLT_Loc_Addr_Intl,WLT_Bill_Contact,WLT_Bill_Contact_Email,WLT_Bill_Phone,WLT_Fax_Phone,WLT_Bill_Addr_Intl1,WLT_Bill_To,WLT_W9_Req,WLT_W9_Rec," & _
          "WLT_Entity,WLT_Primary_ID_Frmt,WLT_Secondary_ID_Frmt,WLT_Remarks,WLT_State1_Lic,WLT_State1_Lic_Number,WLT_State1_Narc_Lic,WLT_State2_Lic," & _
          "WLT_State2_Lic_Number,WLT_State2_Narc_Lic,WLT_Fed_Narc,In_file,Add_Date)" & _
          "Select Fac_Name,[Last Name],[First Name],[Middle Init],Suffix,Title,Degree,Addr1,Addr2,City,State,Zip,[Zip+4],County,Phone,Spec1,Spec2,Spec3,TIN,[1099s]," & _
          "[Prov Type],Status,[Off/Hos],Comment1,Input,Output,Medicare,[Prov Id],PPO,[Eff Date],[Trm Date],Pricing,[Procedure Panel],[Fee Schedule],[Dis Type]," & _
          "[Dis Rate],[PCP Status],[Referreal Status],[Witthold Type],[Witthoild Amt],[PPO ID],[Auto Exception],[OCN Matrix],[Client Id],[Bill Seq],[Bill Name]," & _
          "[Bill Addr1],[Bill Addr2],[Bill City],[Bill State],[Bill Zip],Location,Contract,[Contract Style],AKA,[HCRA NY],[HCRA NY Eff Date],[HCRA MA]," & _
          "[HCRA MA Eff Date],[MIsc13 (Contract part 2)],Pay_To,NPI,REF_D9,WLT_Suffix,WLT_Status,Fax,WLT_Sec_ID,WLT_Loc_Contact,WLT_Loc_Contact_Email," & _
          "WLT_Loc_Addr_Intl,WLT_Bill_Contact,WLT_Bill_Contact_Email,WLT_Bill_Phone,WLT_Fax_Phone,WLT_Bill_Addr_Intl1,WLT_Bill_To,WLT_W9_Req,WLT_W9_Rec," & _
          "WLT_Entity,WLT_Primary_ID_Frmt,WLT_Secondary_ID_Frmt,WLT_Remarks,WLT_State1_Lic,WLT_State1_Lic_Number,WLT_State1_Narc_Lic,WLT_State2_Lic," & _
          "WLT_State2_Lic_Number,WLT_State2_Narc_Lic,WLT_Fed_Narc, '" & strinfile & "', getdate() " & _
          "from " & STRCLIENT_CODE & ".[dbo].WLT1 "
          
x = ExecuteSQL2(mainQry, spErr, sqlRow)
End If ' 20220706 - end if
'20160607 20160511 - end
'20161025

    Dim strExport As String
    '20190913 - ordering by last name, just in case the processors forget to sort.
    '20210816 - if indecs, we are going to get the recs that are not the FACs (first)
    '20241017 - adding Vault to the client selection
    If UCase(STRCLIENT_CODE) = "INDECS" Then
        rsfiles.Open "" & STRCLIENT_CODE & ".dbo.WLT1 where TITLE <> '77' order by [Last Name]", shConn, adOpenStatic, adLockOptimistic
    Else '20241105 - UCase(STRCLIENT_CODE) = "VAULT" we are going to let it fall in here
        rsfiles.Open "" & STRCLIENT_CODE & ".dbo.WLT1 order by [Last Name]", shConn, adOpenStatic, adLockOptimistic
    End If
    Set fs = CreateObject("Scripting.FileSystemObject")
    Set objFS = fs.OpenTextFile(strFILE, ForWriting, True, 0)
    Do Until rsfiles.EOF

         strExport = Left(rsfiles!TIN & Space(9), 9) & _
         Left(rsfiles!WLT_Suffix & Space(4), 4) & _
         Left(rsfiles!TIN & Space(9), 9) & _
         Left(rsfiles![Prov Id] & Space(20), 20) & _
         Left(rsfiles!WLT_Status & Space(1), 1) & _
         Left(rsfiles![Last Name] & Space(20), 20) & _
         Left(rsfiles![First Name] & Space(20), 20) & _
         Left(rsfiles![Middle Init] & Space(1), 1) & _
         Left(rsfiles!Degree & Space(10), 10) & _
         Left(rsfiles!Fac_Name & Space(40), 40) & _
         Left(rsfiles!Addr1 & Space(40), 40) & _
         Left(rsfiles!Addr2 & Space(40), 40) & _
         Left(rsfiles!city & Space(34), 34) & _
         Left(rsfiles!State & Space(2), 2) & _
         Left(rsfiles!Zip & Space(5), 5) & _
         Left(rsfiles![Zip+4] & Space(5), 5) & _
         Left(rsfiles!Phone & Space(20), 20) & _
         Left(rsfiles!Fax & Space(20), 20) & _
         Left(rsfiles!Spec1 & Space(5), 5) & _
         Space(5) & _
         Space(5)
         
         strExport = strExport & _
         Left(rsfiles![Bill Name] & Space(40), 40) & _
         Left(rsfiles![Bill Addr1] & Space(40), 40) & _
         Left(rsfiles![Bill Addr2] & Space(40), 40) & _
         Left(rsfiles![Bill City] & Space(34), 34) & _
         Left(rsfiles![Bill State] & Space(2), 2) & _
         Left(rsfiles![Bill Zip] & Space(10), 10) & _
         Left(rsfiles!NPI & Space(10), 10) & _
         Left(rsfiles!WLT_Sec_ID & Space(9), 9) & _
         Left(rsfiles!WLT_Loc_Contact & Space(40), 40) & _
         Left(rsfiles!WLT_Loc_Contact_Email & Space(40), 40) & _
         Left(rsfiles!WLT_Loc_Addr_Intl & Space(1), 1) & _
         Left(rsfiles!WLT_Bill_Contact & Space(40), 40) & _
         Left(rsfiles!WLT_Bill_Contact_Email & Space(40), 40) & _
         Left(rsfiles!WLT_Bill_Phone & Space(20), 20) & _
         Left(rsfiles!WLT_Fax_Phone & Space(20), 20) & _
         Left(rsfiles!WLT_Bill_Addr_Intl1 & Space(1), 1) & _
         Left(rsfiles!WLT_Bill_to & Space(1), 1) & _
         Left(rsfiles!WLT_W9_Req & Space(10), 10) & _
         Left(rsfiles!WLT_W9_Rec & Space(10), 10) & _
         Left(rsfiles!WLT_Entity & Space(1), 1) & _
         Left(rsfiles!WLT_Primary_ID_Frmt & Space(1), 1) & _
         Left(rsfiles!WLT_Secondary_ID_Frmt & Space(1), 1) & _
         Left(rsfiles!WLT_Remarks & Space(40), 40)
         
         If flgWLTPTEType = "Y" Then
         strExport = strExport & _
             Left(rsfiles!WLT_State1_Lic & Space(2), 2) & _
             Left(rsfiles!WLT_State1_Lic_Number & Space(9), 9) & _
             Left(rsfiles!WLT_State1_Narc_Lic & Space(9), 9) & _
             Left(rsfiles!WLT_State2_Lic & Space(2), 2) & _
             Left(rsfiles!WLT_State2_Lic_Number & Space(9), 9) & _
             Left(rsfiles!WLT_State2_Narc_Lic & Space(9), 9) & _
             Left(rsfiles!WLT_Fed_Narc & Space(9), 9) & _
             Left(rsfiles![WLT_PTE_Type] & Space(5), 5) & _
             Space(80)
         '20220505 - was just space 85 w/o the other Prov Type
         'Space (85)
         Else
             strExport = strExport & _
             Left(rsfiles!WLT_State1_Lic & Space(2), 2) & _
             Left(rsfiles!WLT_State1_Lic_Number & Space(9), 9) & _
             Left(rsfiles!WLT_State1_Narc_Lic & Space(9), 9) & _
             Left(rsfiles!WLT_State2_Lic & Space(2), 2) & _
             Left(rsfiles!WLT_State2_Lic_Number & Space(9), 9) & _
             Left(rsfiles!WLT_State2_Narc_Lic & Space(9), 9) & _
             Left(rsfiles!WLT_Fed_Narc & Space(9), 9) & _
             Left(rsfiles![Prov Type] & Space(5), 5) & _
             Space(80)
             '20220706 - changed the above to Space(80) from Space(85) to make it mirror the export.
         End If

        Call objFS.WriteLine(strExport)
        'Screen_Message rsFiles!Fee_Convert_Sched & " " & rsFiles!Fee_Schedule_CPT_Code
        rsfiles.MoveNext
    Loop
    rsfiles.Close
    objFS.Close

'20210816
'20241017 - adding Vault
    If UCase(STRCLIENT_CODE) = "INDECS" Or UCase(STRCLIENT_CODE) = "VAULT" Then
        rsfiles.Open "" & STRCLIENT_CODE & ".dbo.WLT1 where TITLE = '77' order by [Last Name]", shConn, adOpenStatic, adLockOptimistic
'        strFILE = "FAC_" & strFILE
        strFILE = flgClientDir & "\" & "FAC_" & "prv_" & inputFile
    Set objFS = fs.OpenTextFile(strFILE, ForWriting, True, 0)
    Do Until rsfiles.EOF

         strExport = Left(rsfiles!TIN & Space(9), 9) & _
         Left(rsfiles!WLT_Suffix & Space(4), 4) & _
         Left(rsfiles!TIN & Space(9), 9) & _
         Left(rsfiles![Prov Id] & Space(20), 20) & _
         Left(rsfiles!WLT_Status & Space(1), 1) & _
         Left(rsfiles![Last Name] & Space(20), 20) & _
         Left(rsfiles![First Name] & Space(20), 20) & _
         Left(rsfiles![Middle Init] & Space(1), 1) & _
         Left(rsfiles!Degree & Space(10), 10) & _
         Left(rsfiles!Fac_Name & Space(40), 40) & _
         Left(rsfiles!Addr1 & Space(40), 40) & _
         Left(rsfiles!Addr2 & Space(40), 40) & _
         Left(rsfiles!city & Space(34), 34) & _
         Left(rsfiles!State & Space(2), 2) & _
         Left(rsfiles!Zip & Space(5), 5) & _
         Left(rsfiles![Zip+4] & Space(5), 5) & _
         Left(rsfiles!Phone & Space(20), 20) & _
         Left(rsfiles!Fax & Space(20), 20) & _
         Left(rsfiles!Spec1 & Space(5), 5) & _
         Space(5) & _
         Space(5)
         
         strExport = strExport & _
         Left(rsfiles![Bill Name] & Space(40), 40) & _
         Left(rsfiles![Bill Addr1] & Space(40), 40) & _
         Left(rsfiles![Bill Addr2] & Space(40), 40) & _
         Left(rsfiles![Bill City] & Space(34), 34) & _
         Left(rsfiles![Bill State] & Space(2), 2) & _
         Left(rsfiles![Bill Zip] & Space(10), 10) & _
         Left(rsfiles!NPI & Space(10), 10) & _
         Left(rsfiles!WLT_Sec_ID & Space(9), 9) & _
         Left(rsfiles!WLT_Loc_Contact & Space(40), 40) & _
         Left(rsfiles!WLT_Loc_Contact_Email & Space(40), 40) & _
         Left(rsfiles!WLT_Loc_Addr_Intl & Space(1), 1) & _
         Left(rsfiles!WLT_Bill_Contact & Space(40), 40) & _
         Left(rsfiles!WLT_Bill_Contact_Email & Space(40), 40) & _
         Left(rsfiles!WLT_Bill_Phone & Space(20), 20) & _
         Left(rsfiles!WLT_Fax_Phone & Space(20), 20) & _
         Left(rsfiles!WLT_Bill_Addr_Intl1 & Space(1), 1) & _
         Left(rsfiles!WLT_Bill_to & Space(1), 1) & _
         Left(rsfiles!WLT_W9_Req & Space(10), 10) & _
         Left(rsfiles!WLT_W9_Rec & Space(10), 10) & _
         Left(rsfiles!WLT_Entity & Space(1), 1) & _
         Left(rsfiles!WLT_Primary_ID_Frmt & Space(1), 1) & _
         Left(rsfiles!WLT_Secondary_ID_Frmt & Space(1), 1) & _
         Left(rsfiles!WLT_Remarks & Space(40), 40)
         
         strExport = strExport & _
         Left(rsfiles!WLT_State1_Lic & Space(2), 2) & _
         Left(rsfiles!WLT_State1_Lic_Number & Space(9), 9) & _
         Left(rsfiles!WLT_State1_Narc_Lic & Space(9), 9) & _
         Left(rsfiles!WLT_State2_Lic & Space(2), 2) & _
         Left(rsfiles!WLT_State2_Lic_Number & Space(9), 9) & _
         Left(rsfiles!WLT_State2_Narc_Lic & Space(9), 9) & _
         Left(rsfiles!WLT_Fed_Narc & Space(9), 9) & _
         Space(85)

        Call objFS.WriteLine(strExport)
        'Screen_Message rsFiles!Fee_Convert_Sched & " " & rsFiles!Fee_Schedule_CPT_Code
        rsfiles.MoveNext
    Loop
    rsfiles.Close
    objFS.Close
    End If
'20210816

End Function
Function Export_WLT_PPO()

'20130723 - we dont want to create the PPO files if the file is empty
      rsfiles.Open "Select Count(*) as RecCount from " & STRCLIENT_CODE & ".dbo.WLT_PPO", shConn, adOpenStatic, adLockOptimistic
      If rsfiles!RecCount > 0 Then
      rsfiles.Close
'20130723 - if we have files to export, create the file and carry on.

'Public shConn As New ADODB.Connection
'Public rsFiles As New ADODB.Recordset

'djs - 20090911 - dates standardized
'First we need to change the dates to the MM/DD/YYYY format:
mainQry = "Update " & STRCLIENT_CODE & ".dbo.WLT_PPO SET Effective_Date = SUBSTRING(Effective_Date, 5, 2) + '/' + RIGHT(Effective_Date, 2) + '/' + LEFT(Effective_Date, 4)"
x = ExecuteSQL2(mainQry, spErr, sqlRow)
mainQry = "Update " & STRCLIENT_CODE & ".dbo.WLT_PPO SET Termination_Date = SUBSTRING(Termination_Date, 5, 2) + '/' + RIGHT(Termination_Date, 2) + '/' + LEFT(Termination_Date, 4)"
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'end djs - 20090911

'(20121217) - 20121102 - found errors are making it to WLT_PPO file - not supposed to
mainQry = "DELETE from " & STRCLIENT_CODE & ".dbo.WLT_PPO WHERE [WLT_Unique_ID] LIKE '%BLIerr%'"
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20121102 - end

'20190530 - WLT identity key
            '20170831 - flgUse_BLI_Key_Xref logic
            If UCase(flgUse_BLI_Key_Xref) = "Y" Then
            mainQry = " update " & STRCLIENT_CODE & ".dbo.WLT_PPO set [WLT_Unique_ID] = " & STRCLIENT_CODE & ".dbo.BLI_Key_Xref.ident " & _
            "  " & _
            " from " & _
            " " & STRCLIENT_CODE & ".dbo.WLT_PPO join " & STRCLIENT_CODE & ".dbo.BLI_Key_Xref on (" & STRCLIENT_CODE & ".dbo.WLT_PPO.[WLT_Unique_ID] = " & STRCLIENT_CODE & ".dbo.BLI_Key_Xref.BLI_ID) "
            x = ExecuteSQL2(mainQry, spErr, sqlRow)
            
            '20190326 - right here, we only want the ones that we have matches for...
            mainQry = " update " & STRCLIENT_CODE & ".dbo.WLT_PPO set [WLT_Unique_ID] = 'BLI' + right('00000000' + [WLT_Unique_ID],8) " & _
            " where isnumeric([WLT_Unique_ID]) = 1 "
            
            x = ExecuteSQL2(mainQry, spErr, sqlRow)
            End If
            '20170831 - flgUse_BLI_Key_Xref logic end
'20190530 - end

'20161025
'20160607 20160511 - lets import into WLT_PPO_History
strinfile = inputFile
mainQry = "insert into " & STRCLIENT_CODE & ".[dbo].[WLT_PPO_History]( " & _
          "WLT_Prov_ID,WLT_Prov_suffix,WLT_PPO_number,Effective_Date,Termination_Date,WLT_Filler,WLT_Override_Discount," & _
          "WLT_Override_Fee_Sched , WLT_Override_Withhold, WLT_Unique_ID, WLT_Work_Comp, WLT_Filler2, In_file, Add_Date)" & _
          "Select WLT_Prov_ID,WLT_Prov_suffix,WLT_PPO_number,Effective_Date,Termination_Date,WLT_Filler,WLT_Override_Discount," & _
          "WLT_Override_Fee_Sched , WLT_Override_Withhold, WLT_Unique_ID, WLT_Work_Comp, WLT_Filler2, '" & strinfile & "', getdate()" & _
          "from " & STRCLIENT_CODE & ".[dbo].WLT_PPO "

x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20160607 20160511 - end
'20161025

    Dim strExport_PPO As String
    rsfiles.Open "" & STRCLIENT_CODE & ".dbo.WLT_PPO", shConn, adOpenStatic, adLockOptimistic
    Set fs = CreateObject("Scripting.FileSystemObject")
    Set objFS = fs.OpenTextFile(strPPOFile, ForWriting, True, 0)
    Do Until rsfiles.EOF

'orig
'Left(rsFiles!Effective_Date & Space(10), 10) & _

         strExport_PPO = Left(rsfiles!WLT_Prov_ID & Space(9), 9) & _
         Left(rsfiles!WLT_Prov_suffix & Space(4), 4) & _
         Left(rsfiles!WLT_PPO_number & Space(5), 5) & _
         Left(rsfiles!Effective_Date & Space(10), 10) & _
         Left(rsfiles!Termination_Date & Space(10), 10) & _
         Space(9) & _
         Left(rsfiles!WLT_Override_Discount & Space(5), 5) & _
         Left(rsfiles!WLT_Override_Fee_Sched & Space(5), 5) & _
         Left(rsfiles!WLT_Override_Withhold & Space(5), 5) & _
         Left(rsfiles!WLT_Unique_ID & Space(20), 20) & _
         Left(rsfiles!WLT_Work_Comp & Space(1), 1) & _
         Space(15)

        Call objFS.WriteLine(strExport_PPO)
        'Screen_Message rsFiles!Fee_Convert_Sched & " " & rsFiles!Fee_Schedule_CPT_Code
        rsfiles.MoveNext
    Loop
    rsfiles.Close
    objFS.Close

'20130723 - we don't have anything to export, so close it out and carry on
      Else
      rsfiles.Close
      'no need to write the WLT_PPO files w/ a length of zero
      End If
'20130723 - end if
End Function

