Attribute VB_Name = "mod_frmMain_updates"
'************************
'this will hold generic form updating that we should never
'have to look at unless we add more visible steps to frmMain.
'************************
Function frmMain_update1()

frmMain.Drive1.Visible = False
frmMain.Dir1.Visible = False
frmMain.File1.Visible = False
'frmMain.Drive2.Visible = False
'frmMain.Dir2.Visible = False
frmMain.cmdProcRpt.SetFocus
frmMain.cmdKickoff.Enabled = False
frmMain.lblImport.Visible = False
frmMain.lblDestination.Visible = False
frmMain.lblInFile.Visible = True
frmMain.lblFileList.Visible = True
frmMain.lstFileList.Visible = True

'20170424 - need to make our other buttons not enabled
frmMain.cmdKickoffAlt.Enabled = False
frmMain.cmdSelectAll.Enabled = False
frmMain.txtLocationPath.Visible = False


'frmMain.lblFileListHdr.Visible = True

'20121206
'Dim HowManyFiles As Integer
HowManyFiles = 0
Dim counter As Integer
counter = 0

'20120711 - orig
'For i = 0 To frmMain.File1.ListCount - 1
'    If frmMain.File1.Selected(i) Then
'        inputFile = frmMain.File1.List(i)
'        frmMain.lblFileList.Caption = frmMain.lblFileList.Caption & inputFile & vbCr
'    End If
'Next
'end 20120711 - orig
For integerOfFileSelected = 0 To frmMain.File1.ListCount - 1
    If frmMain.File1.Selected(integerOfFileSelected) Then
    HowManyFiles = HowManyFiles + 1
        inputFile = frmMain.File1.List(integerOfFileSelected)
        'If inputFile Like "*.zip" Or inputFile Like "*.pgp" Then
        'HowManyFiles = HowManyFiles - 1
        'Else
        frmMain.lstFileList.AddItem (inputFile)
        'End If
        'frmMain.lblFileList.Caption = frmMain.lblFileList.Caption & inputFile & vbCr
    End If
Next

'20121206

'20121206 - end
End Function

Function frmMain_update2()

cntDegree = 0
        cntSpec = 0
        cntPPO = 0
        cntOutbound = 0
        cntPRV = 0
        cntCLMgroup = 0
        cntClaims = 0
        cntBLIErr = 0
        cntExternalUpdate = 0
        cntExternalDelete = 0
        cntExternalNonPar = 0
        writeClaimErr = "N"
        flgShowAgain = "N"
        flgKeywordComplete = "N"
        flgDoKeyword = "N"
        flgAbort = "N"
        frmMain.Checky(0).Visible = False
        frmMain.lblStep(0).ForeColor = QBColor(0)
        frmMain.lblStep(0).FontBold = False
        frmMain.lblStep(0).Caption = "Unwrap File"
        frmMain.Checky(1).Visible = False
        frmMain.lblStep(1).ForeColor = QBColor(0)
        frmMain.lblStep(1).FontBold = False
        frmMain.lblStep(1).Caption = "Import Records"
        frmMain.Checky(2).Visible = False
        frmMain.lblStep(2).ForeColor = QBColor(0)
        frmMain.lblStep(2).FontBold = False
        frmMain.lblStep(2).Caption = "Address Validation"
        frmMain.Checky(3).Visible = False
        frmMain.lblStep(3).ForeColor = QBColor(0)
        frmMain.lblStep(3).FontBold = False
        frmMain.lblStep(3).Caption = "Parsing and Keyword Update"
        frmMain.Checky(4).Visible = False
        frmMain.lblStep(4).ForeColor = QBColor(0)
        frmMain.lblStep(4).FontBold = False
        frmMain.lblStep(4).Caption = "Degree Cross Reference"
        frmMain.Checky(5).Visible = False
        frmMain.lblStep(5).ForeColor = QBColor(0)
        frmMain.lblStep(5).FontBold = False
        frmMain.lblStep(5).Caption = "Create BLI Key"
        frmMain.Checky(6).Visible = False
        frmMain.lblStep(6).ForeColor = QBColor(0)
        frmMain.lblStep(6).FontBold = False
        frmMain.lblStep(6).Caption = "Populate Secondary"
        frmMain.Checky(7).Visible = False
        frmMain.lblStep(7).ForeColor = QBColor(0)
        frmMain.lblStep(7).FontBold = False
        frmMain.lblStep(7).Caption = "Check External Database"
        frmMain.Checky(8).Visible = False
        frmMain.lblStep(8).ForeColor = QBColor(0)
        frmMain.lblStep(8).FontBold = False
        frmMain.lblStep(8).Caption = "Check and Update Client DB"
        frmMain.Checky(9).Visible = False
        frmMain.lblStep(9).ForeColor = QBColor(0)
        frmMain.lblStep(9).FontBold = False
        frmMain.lblStep(9).Caption = "Check and Update Virtual DB"
        frmMain.Checky(10).Visible = False
        frmMain.lblStep(10).ForeColor = QBColor(0)
        frmMain.lblStep(10).FontBold = False
        frmMain.lblStep(10).Caption = "PPO Acronym Cross Reference"
        frmMain.Checky(11).Visible = False
        frmMain.lblStep(11).ForeColor = QBColor(0)
        frmMain.lblStep(11).FontBold = False
        frmMain.lblStep(11).Caption = "Specialty Codes Cross Reference"
        frmMain.Checky(12).Visible = False
        frmMain.lblStep(12).ForeColor = QBColor(0)
        frmMain.lblStep(12).FontBold = False
        frmMain.lblStep(12).Caption = "Populate BLI Key to Claims File"
        frmMain.Checky(13).Visible = False
        frmMain.lblStep(13).ForeColor = QBColor(0)
        frmMain.lblStep(13).FontBold = False
        frmMain.lblStep(13).Caption = "Export Providers"
        frmMain.Checky(15).Visible = False
        frmMain.lblStep(15).ForeColor = QBColor(0)
        frmMain.lblStep(15).FontBold = False
        frmMain.lblStep(15).Caption = "Check for Data Errors"

        frmMain.lblExport1.Visible = False
        frmMain.lblExpFile1.Visible = False
        frmMain.lblExport2.Visible = False
        frmMain.lblExpFile2.Visible = False

        strTemp = ""

        inputPath = frmMain.Dir1.Path
        '20120711 - orig
        'inputFile = frmMain.File1.List(i)
        'end - 20120711 - orig

        inputFile = frmMain.File1.List(integerOfFileSelected)
        '20120702 - djs this gets rid of box where you decide to put unwrapped file.
        'now it finds 'inbound\', gets position, then sets path to drop unwrapped
        'files to the n:\client\inbound\ directory.
        'destPath = frmMain.Dir2.Path

'20170921 - we need to notify the use that we have above 35 files we are running, and they need to be sure
'           to return to the program and perform Part_2 actions
'If UCase(frmMain.Dir1) Like "*ADVANTEK*" Then
'20171010 - need the parenthesis around the integer to say either of those true AND PKN dir true
If (integerOfFileSelected = 34 Or integerOfFileSelected = 69) And (UCase(frmMain.Dir1) Like "*PKN061*") Then
'Stop
    MsgBox "Pekin upload batch file limit.  You have more than 35 files, subsequent files will be written to a Part_2 / Part_3 subfolder. ", vbOKOnly, "Make a Sticky Note - Pekin's got a Part 2 today!"
    Screen.MousePointer = vbDefault
End If


'20170921

        '20130219 - this is where want to put the unwrapped file - for testing.
        'Position = InStr(inputPath, "inbound_test")
        'destPath = Left(inputPath, Position + 11)
        '20130219 - this is where we want to put the unwrapped file - like normal.
        Position = InStr(inputPath, "inbound")
        destPath = Left(inputPath, Position + 6)
        frmMain.lblClientCode.Caption = ""
        frmMain.lblInFile.Caption = inputFile
        DoEvents
        Screen.MousePointer = vbHourglass

        '20121206 - start of file number tracker.
        'Dim counter
        'counter = 0
        frmMain.lblFileOfFile.Caption = counter + 1 & " of " & HowManyFiles
        counter = counter + 1
        'orig
        'frmMain.lblFileOfFile.Caption = integerOfFileSelected + 1 & " of " & HowManyFiles
        '20121206 - end
End Function

Function frmMain_update3()

        x = Step_Complete(0, "File Unwrapped")
        DoEvents
        Screen.MousePointer = vbDefault
        'x = ShortDelay()
        Screen.MousePointer = vbHourglass
        strImportFailed = "N"

End Function
Function InboundCounts()

If flgPPO_Routing = "Y" Or flgPPO_Routing = "y" Then 'nothing, we already have our inbound count.
Else
'20110909 - the first count is grabbed here:  ImportData()
'20100223 - we need this for inbound counts variable
        mainQry = "Select Count(BLI_key) As Total FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
        "WHERE in_file='" & inputFile & "'"
'20200406 - this should solve the issue with the duplicates in the UnitedHealthAdmin UHA CLMWR files.
'we will select the distinct BLI_Key.  this was approved in november 2019, but not implemented.
        
'20210708 - for indecs we are making our duplicate entries at import, so we want to get where the [82_type] <> '9' (i used 9 to denote a dup)
'20210806 - adding and [82_type] <> 7
'20241017 - adding VAULT to the client selection
If UCase(STRCLIENT_CODE) = "INDECS" Or UCase(STRCLIENT_CODE) = "VAULT" Then
        mainQry = "Select Count(BLI_key) As Total FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
        "WHERE in_file='" & inputFile & "' and [82_type] <> 9 and [82_type] <> 7 "
End If
'20210708 - end

'        mainQry = "Select COUNT(DISTINCT BLI_Key) As Total FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
'            "WHERE in_file='" & inputFile & "'"
        x = ExecuteSQL(mainQry, rscol, rsmodal)
        cntClaims1 = rscol(0, 0)
'20100223 - end of inbound claims variable
End If

End Function
Function frmMain_inbound_counts()

        '20140106 - alert user if files begin with "bli_" they will have to rename if they are sure they are good to be run
        'If Left(inputFile, 4) = "bli_" Then
        If UCase(Left(inputFile, 4)) = "BLI_" Then
            spErr = "This file, " & inputFile & ", begins with bli_ .  I don't think you should run this.  If you do want to run these, please shut down the surehit process and rename the file."
            x = MsgBox(spErr & vbCrLf & vbCrLf & "Whatcha wanna do?  Choose OK to continue to next file and CANCEL to end the program.", vbOKCancel, "File that starts with BLI_")
            mainQry = "if exists (select * from tempdb..sysobjects where name = '##ReProcess') drop table ##ReProcess"
            x = ExecuteSQL2(mainQry, spErr, sqlRow)
        'spErr = ""
        End If

'20100302 - DJS - adjusting for where we have flgPPO_Routing, need orig value.
If flgPPO_Routing = "Y" Or flgPPO_Routing = "y" Then 'nothing, we already have our inbound count.
        x = Step_Complete(1, cntClaims1 & " records were imported")
        mainQry = "INSERT INTO Process_Report (in_file,client_code,unwrap,import) " & _
            "VALUES ('" & inputFile & "','" & STRCLIENT_CODE & "','Completed','" & cntClaims1 & "')"
        x = ExecuteSQL2(mainQry, spErr, sqlRow)


        frmMain.lblClientCode.Caption = STRCLIENT_CODE
        DoEvents
        Screen.MousePointer = vbDefault

        If cntClaims1 = 0 Then
            MsgBox ("No records were imported from file **" & inputFile & "**.  The file will be skipped")
            'GoTo WriteToClaims_Error
        End If

        '20120529
        If Len(spErr) > 0 Then
            x = MsgBox(spErr & vbCrLf & vbCrLf & "Whatcha wanna do?  Choose OK to continue to next file and CANCEL to end the program.", vbOKCancel, "Houston, we have a problem... ERROR")
            mainQry = "if exists (select * from tempdb..sysobjects where name = '##ReProcess') drop table ##ReProcess"
            x = ExecuteSQL2(mainQry, spErr, sqlRow)
            flgDuplicateFileDetected = "Y"
        spErr = ""
        Exit Function
        '20130605 - need to jump to "skipped"
        End If
    '20120207 - this is where it errors
    '?err.Description
    '[Microsoft][ODBC SQL Server Driver][SQL Server]Violation of PRIMARY KEY constraint 'PK_EDI_Providers_1'.
    'Cannot insert duplicate key in object 'dbo.EDI_Providers'.
'    If Len(Err.Description) > 0 Then
'        If InStr(1, UCase(Err.Description), "DUPLICATE") = 0 Then
'            myERR = "SP Error on **" & SQL & "**" & vbCrLf & Err.Number & vbCrLf & Err.Description
'            ExecuteSP = 2
'        Else
'            Err.Number = 0
'            ExecuteSP = 0
'            myERR = ""
'        End If

'    End If

'    If Err.Number <> 0 Then
'        myERR = "SP Error on **" & SQL & "**" & vbCrLf & Err.Number & vbCrLf & Err.Description
'        ExecuteSP = 2
'    End If

Else

        x = Step_Complete(1, cntClaims1 & " records were imported")
        mainQry = "INSERT INTO Process_Report (in_file,client_code,unwrap,import) " & _
            "VALUES ('" & inputFile & "','" & STRCLIENT_CODE & "','Completed','" & cntClaims1 & "')"
        x = ExecuteSQL2(mainQry, spErr, sqlRow)

        frmMain.lblClientCode.Caption = STRCLIENT_CODE
        DoEvents
        Screen.MousePointer = vbDefault

        If cntClaims1 = 0 Then
            MsgBox ("No records were imported from file **" & inputFile & "**.  The file will be skipped")
            'GoTo WriteToClaims_Error
        End If

        '20121004 - what if we get duplicate file entry?
        If spErr Like "*Violation of PRIMARY KEY constraint 'PK_Process_Report'*" Then
        'Stop
        flgDuplicateFileDetected = "Y"
        x = MsgBox(spErr & vbCrLf & vbCrLf & "We've tried to run a file that has already been processed.  Choose OK to continue to next file.", vbOKCancel, "ERROR: Duplicate File Detected!")
        Exit Function
        End If
        '20121004 - end duplicate file

         '20140106 - alert user if files begin with "bli_" they will have to rename if they are sure they are good to be run
        'If Left(inputFile, 4) = "bli_" Then
        If UCase(Left(inputFile, 4)) = "BLI_" Then
            spErr = "This file, " & inputFile & ", begins with bli_ .  I don't think you should run this.  If you do want to run these, please shut down the surehit process and rename the file."
            x = MsgBox(spErr & vbCrLf & vbCrLf & "Whatcha wanna do?  Choose OK to continue to next file and CANCEL to end the program.", vbOKCancel, "File that starts with BLI_")
            mainQry = "if exists (select * from tempdb..sysobjects where name = '##ReProcess') drop table ##ReProcess"
            x = ExecuteSQL2(mainQry, spErr, sqlRow)
        spErr = ""
        End If

        '20120529
        If Len(spErr) > 0 Then
            x = MsgBox(spErr & vbCrLf & vbCrLf & "Whatcha wanna do?  Choose OK to continue to next file and CANCEL to end the program.", vbOKCancel, "Houston, we have a problem... ERROR")
            mainQry = "if exists (select * from tempdb..sysobjects where name = '##ReProcess') drop table ##ReProcess"
            x = ExecuteSQL2(mainQry, spErr, sqlRow)
        spErr = ""
        End If
End If
'end 20100302 - enhancement

        'x = ShortDelay()
        Screen.MousePointer = vbHourglass


End Function

Function frmMain_step_2_done()

x = Step_Complete(2, "Addresses Validated")

End Function
Function frmMain_step_3_done()

'20140918 - need to keep the 85_last_org as a last name if it's for RetePay
If flgRetePay_Export = "Y" Then
    SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers SET [Sub_Name] = '' WHERE [85_first] is null or ltrim(rtrim([85_first])) = '' "
    x = ExecuteSQL2(SQL, spErr, sqlRow)
End If
'20140918 - end

        x = Step_Complete(3, "Parsing and Keywords Update Complete")
        x = UpdateReporter("parsing='Completed'")
        DoEvents
        Screen.MousePointer = vbDefault
        'x = ShortDelay()
        Screen.MousePointer = vbHourglass
End Function

Function Screen_catch_up()

DoEvents
Screen.MousePointer = vbDefault
'x = ShortDelay()

End Function

Function Screen_catch_up2()

DoEvents
Screen.MousePointer = vbDefault
'x = ShortDelay()
Screen.MousePointer = vbHourglass

End Function
Function Clean_Inbound_Chars()
        SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
                    "set [85_last_org] = replace([85_last_org], '-', ' ') "
        x = ExecuteSQL2(SQL, spErr, sqlRow)
        
        SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
                    "set [85_last_org] = replace([85_last_org], '.', ' ') "
        x = ExecuteSQL2(SQL, spErr, sqlRow)
                
        SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
                    "set [85_last_org] = replace([85_last_org], '  ', ' ') "
        x = ExecuteSQL2(SQL, spErr, sqlRow)
        
        SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
                    "set [82_middle] = replace([82_middle], '.', ' ') "
        x = ExecuteSQL2(SQL, spErr, sqlRow)
        
        
End Function
Function Billing_Address_POBOX_Keep_Dashes()
        '20210428 - UHA had an issue (but everyone could) where the PO BOX inbound had
        'PO BOX 95000-7715 and address validation returned only PO BOX 95000
        'this will move the original address to ZP4 address when
        '1) validated address is the same as the x number of chars in inbound address
        '2) both addresses are PO BOX's
        '3) our inbound billing address had a hyphen.
        
        SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
                    "set [zp4_addr1] = [85_Addr1] " & _
                    "where left([85_Addr1],len(zp4_addr1)) = [zp4_addr1] " & _
                    "and zp4_addr1 like '%PO BOX %' and [85_Addr1] like '%PO BOX %' " & _
                    "and [85_Addr1] like '%-%' "
        x = ExecuteSQL2(SQL, spErr, sqlRow)
        '20210428 - end
End Function
Function Clean_Special_Chars_For_Keys()
'20200407 - use bli_last_org
        SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
                    "set [85_last_org] = replace([85_last_org], '-', ' ') "
        x = ExecuteSQL2(SQL, spErr, sqlRow)
        
        SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
                    "set [85_last_org] = replace([85_last_org], '.', ' ') "
        x = ExecuteSQL2(SQL, spErr, sqlRow)
                
        SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
                    "set [85_last_org] = replace([85_last_org], '  ', ' ') "
        x = ExecuteSQL2(SQL, spErr, sqlRow)
        
        SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
                    "set [bli_last_org] = replace([bli_last_org], '-', ' ') "
        x = ExecuteSQL2(SQL, spErr, sqlRow)
        
        SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
                    "set [bli_last_org] = replace([bli_last_org], '.', ' ') "
        x = ExecuteSQL2(SQL, spErr, sqlRow)
                
        SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
                    "set [bli_last_org] = replace([bli_last_org], '  ', ' ') "
        x = ExecuteSQL2(SQL, spErr, sqlRow)
        
        '20200419 - lets do the FA_Last_Org also
        SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
                    "set [FA_Last_Org] = replace([FA_Last_Org], '-', ' ') where FA_Last_Org is not null"
        x = ExecuteSQL2(SQL, spErr, sqlRow)
        
        SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
                    "set [FA_Last_Org] = replace([FA_Last_Org], '.', ' ') where FA_Last_Org is not null"
        x = ExecuteSQL2(SQL, spErr, sqlRow)
                
        SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
                    "set [FA_Last_Org] = replace([FA_Last_Org], '  ', ' ') where FA_Last_Org is not null"
        x = ExecuteSQL2(SQL, spErr, sqlRow)
        '20200419 - end
        'SQL = "UPDATE " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
                    "set [82_middle] = replace([82_middle], '.', ' ') "
        'x = ExecuteSQL2(SQL, spErr, sqlRow)
        
End Function
Function DegreeLogic()

'20170622 - we want to update our degree with that of specialty_code table if it exists
        SQL = "UPDATE a SET a.PRV_Degree = b.spec_degree " & _
              "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers a " & _
                    "INNER JOIN surehit.dbo.Specialty_code b " & _
                    "ON a.Spec_Code = b.Spec_Inbound_Spec " & _
                    "AND a.client_code = b.spec_client_code where a.client_code = b.spec_client_code " & _
                    "and ltrim(rtrim(b.spec_degree)) <> '' and len(ltrim(rtrim(a.[82_last_org]))) > 0 "
        x = ExecuteSQL2(SQL, spErr, sqlRow)
'20170622 - end

        mainQry = "Select count(a.PRV_Degree) from  " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a where  not exists " & _
            "(select b.Incoming_Degree from dbo.Degree_table b where a.PRV_Degree=b.Incoming_Degree) and not a.PRV_Degree = ' '"
        x = ExecuteSQL(mainQry, rscol, rsmodal)

        If Trim(rscol(0, 0)) = 0 Then
            Call UpdateDegree
            If Len(spErr) > 0 Then GoTo SP_SQL_Error
            x = Step_Complete(4, "Degrees Updated (none unmatched)")
            x = UpdateReporter("degree='Matched'")
        Else
            Screen.MousePointer = vbDefault
            frmDegree.Show 1
            If flgAbort <> "N" Then GoTo Aborted
            Screen.MousePointer = vbHourglass
'not sure if this works
            Call UpdateDegree
            If Len(spErr) > 0 Then GoTo SP_SQL_Error
            x = Step_Complete(4, "Degrees Updated (" & cntDegree & " degrees inserted)")
            x = UpdateReporter("degree='" & cntDegree & " added'")
        End If

        Exit Function
SP_SQL_Error: 'we need an error
    x = MsgBox(spErr & vbCrLf & vbCrLf & "Whatcha wanna do?  Choose OK to continue to next file and CANCEL to end the program.", vbOKCancel, "Houston, we have a problem... ERROR")
    mainQry = "if exists (select * from tempdb..sysobjects where name = '##ReProcess') drop table ##ReProcess"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    spErr = ""
Aborted: 'don't know what this would be
'Stop
'stopstopstop
End Function

Function frmMain_Step_5_Done()

If flgNewKey = "Y" Then
            x = Step_Complete(5, "BLI Key Created (NEW key)")
            x = UpdateReporter("create_key='New Key'")
        Else
            x = Step_Complete(5, "BLI Key Created (OLD key)")
            x = UpdateReporter("create_key='Old Key'")
        End If
        DoEvents
        Screen.MousePointer = vbDefault
        'x = ShortDelay()
        Screen.MousePointer = vbHourglass

End Function

Function frmMain_Step_6_Done()

mainQry = "Select Count(BLI_key) As Total FROM " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers"
x = ExecuteSQL(mainQry, rscol, rsmodal)
cntSecondary1 = Trim(rscol(0, 0))
x = Step_Complete(6, cntSecondary1 & " records moved to Secondary")
x = UpdateReporter("secondary='" & Trim(rscol(0, 0)) & "'")
DoEvents

End Function

Function Screen_Catch_up3()

            frmMain.Checky(5).Visible = False
            frmMain.lblStep(5).ForeColor = QBColor(0)
            frmMain.lblStep(5).FontBold = False
            frmMain.lblStep(5).Caption = "Create BLI Key"
            frmMain.Checky(6).Visible = False
            frmMain.lblStep(6).ForeColor = QBColor(0)
            frmMain.lblStep(6).FontBold = False
            frmMain.lblStep(6).Caption = "Populate Secondary"

End Function

Function Screen_Errors_Resolved()

        x = Step_Complete(15, "Data Errors Resolved")
        DoEvents

End Function

Function Name_As_Office_Logic()

'20130613 - Added from KYH program
If flgName_as_Office = "Y" Or flgName_as_Office = "y" Then
       mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers SET [FA_last_org] = " & _
       "left(Replace((Ltrim(rtrim([82_first]))) + ' ' + (Ltrim(rtrim([82_Middle]))) + ' ' + (Ltrim(rtrim([82_Last_org]))) + ' ' + " & _
       "(Ltrim(rtrim([82_suffix]))) + ' ' + (Ltrim(rtrim([PRV_Degree]))), '  ', ' '),50)" & _
       "where [82_first] is not null and Len((Ltrim(rtrim([82_first])))) >= '1'"
       x = ExecuteSQL2(mainQry, spErr, sqlRow)
End If
'20130613 - end
If flgClient_Export_Format = "Luminx" Then
'20180413 - setting left 50 here
    mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers SET Office_Sent = " & _
    "left(Replace((Ltrim(rtrim([82_first]))) + ' ' + (Ltrim(rtrim([82_Middle]))) + ' ' + (Ltrim(rtrim([82_Last_org]))) + ' ' + " & _
    "(Ltrim(rtrim([82_suffix]))) + ' ' + (Ltrim(rtrim([PRV_Degree]))), '  ', ' '), 50)" & _
    "where [82_first] is not null and Len((Ltrim(rtrim([82_first])))) >= '1'"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    'If Len(spErr) > 0 Then GoTo SP_SQL_Error
End If
If flgClient_Export_Format = "Luminx" Then
'20180413 - setting left 50 here
    mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers SET Office_Sent = " & _
    "left((Ltrim(rtrim([85_last_org]))), 50) where Office_Sent is null or " & _
    "Len((Ltrim(rtrim(Office_Sent)))) = '0'"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    'If Len(spErr) > 0 Then GoTo SP_SQL_Error
End If
'end djs - 20090519 - creating the "Sent_Office" field in Secondary

'20110107 - djs - Creating Office_Sent as the [85_last_org] where flgName_as_Office = "N"
'20180413 - setting left 50 here
If (flgClient_Export_Format = "Luminx") And (flgName_as_Office = "N" Or flgName_as_Office = "n") Then
    mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers SET Office_Sent = left((Ltrim(rtrim([85_last_org]))),50) "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    'If Len(spErr) > 0 Then GoTo SP_SQL_Error
End If
'end 20110107 - djs
'20130807 - end from luminx
End Function

Function Tin_Exception_Logic()
'20140522 - for ALX_CYP053

'20140630 - set flgUseTinException = "N" for ALX_CYP053 when BCBSNC file
If UCase(inputFile) Like "*JMS_BCBS*" And UCase(STRCLIENT_CODE) = "ALX_CYP053" Then
flgUseTinException = "N"
End If
'20140630 - end set flgUseTinException

    If flgUseTinException = "Y" Then

        mainQry = "INSERT INTO " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers ([85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], " & _
        "[85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], " & _
        "[85_Zip], [85_Country], BLI_ID, [82_Last_org], [82_First], [82_Middle], " & _
        "[82_Prefix], [82_Suffix], Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, " & _
        "FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, " & _
        "ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_leftovers, ZP4_DPVConfirm, " & _
        "ZP4_Addr2, ZP4_Errors, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, " & _
        "ZP4_Zip4_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, In_File, " & _
        "Tel_Number, Fax_Number, PRV_Degree, BLI_Last_Org, NPI, Effective_Date, Termination_Date, PPO_Code, BLI_Key) " & _
        "select a.[85_Last_Org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN],  " & _
        "a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], a.[BLI_ID], a.[82_Last_Org], " & _
        "a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.[Spec_code], a.[Medicare_Number], a.[Medicaid_Number], " & _
        "a.UPIN_Number, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_ZIP, a.FA_Country, a.Zp4_Addr1, " & _
        "a.ZP4_City, a.Zp4_State, a.Zp4_Zip, a.Zp4_Zip4, a.Zp4_leftovers, a.Zp4_DPVConfirm, a.Zp4_Addr2, a.Zp4_Errors, " & _
        "a.Zp4_Addr1_FA, a.Zp4_City_FA, a.Zp4_State_FA, a.Zp4_Zip_FA, a.Zp4_Zip4_FA, a.Zp4_leftovers_FA, a.Zp4_DPVConfirm_FA, " & _
        "a.Zp4_Errors_FA, a.In_File, a.Tel_Number, a.Fax_Number, a.PRV_Degree, a.BLI_Last_Org, a.NPI, CONVERT(Varchar(8), CONVERT(SmallDateTime, ExternalDBs.dbo.Tin_Exception.Effective_Date), 112), CONVERT(Varchar(8), CONVERT(SmallDateTime, ExternalDBs.dbo.Tin_Exception.Term_Date), 112), 'TEMP_PPO', '999999' " & _
        "From " & STRCLIENT_CODE & ".dbo.EDI_Providers a join ExternalDBs.dbo.Tin_Exception on a.[85_SSN_TIN] = ExternalDBs.dbo.Tin_Exception.TIN where ExternalDBs.dbo.Tin_Exception.Term_Date is not null"
   '    "From Secondary_EDI_Providers, Tin_Xref Where (BLI_ID not like ('I%')) and [85_ssn_tin] = Tin_Xref.TIN and (secondary_EDI_Providers.PPO_Code <> 'TRI' and secondary_EDI_Providers.PPO_Code not like ('TRIN%'))"
        x = ExecuteSQL2(mainQry, spErr, sqlRow)



        mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers SET PPO_Code = 'ACS', In_File = '" & inputFile & "', Client_Code = '" & STRCLIENT_CODE & "' " & _
        "FROM " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers JOIN " & STRCLIENT_CODE & ".dbo.EDI_Networks n ON " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.bli_id = n.bli_ID where n.PPO_Code = 'ACS' "
        x = ExecuteSQL2(mainQry, spErr, sqlRow)

        mainQry = "Delete from " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers where PPO_Code = 'TEMP_PPO' "
        x = ExecuteSQL2(mainQry, spErr, sqlRow)

    End If

End Function

Function Check_Size_of_Secondary()
'20121010 - we want to check the size of Secondary.  Don't believe it should be Zero, if so, send alert.
Dim NewcntSecondary As Integer


'20170705 - we want to de-dup secondary (PSE006 only right now) and get the max effective
'shConn.Execute "IF OBJECT_ID('[view_Secondary_" & STRCLIENT_CODE & "]', 'V') IS NOT NULL DROP VIEW [view_Secondary_" & STRCLIENT_CODE & "] "
If UCase(STRCLIENT_CODE) = "PSE006" Then

        mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers SET " & _
        "termination_date = '99999999' where ltrim(rtrim(termination_date)) = '' "
        x = ExecuteSQL2(mainQry, spErr, sqlRow)
        
'shConn.Execute "CREATE VIEW [dbo].[view_Secondary_" & STRCLIENT_CODE & "] AS " & _
            "SELECT min(effective_date) as effective_date, termination_date, ppo_code, bli_id, count(*) as occurance " & _
            "From " & STRCLIENT_CODE & ".dbo.secondary_edi_providers " & _
            "  " & _
            "GROUP BY termination_date, ppo_code, bli_id "
            
mainQry = "DELETE FROM " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers " & _
               "FROM " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers P " & _
               "Join " & _
               "( " & _
               "SELECT max(effective_date) as effective_date, termination_date, ppo_code, bli_id, count(*) as occurance " & _
               "From " & STRCLIENT_CODE & ".dbo.secondary_edi_providers " & _
               "GROUP BY termination_date, ppo_code, bli_id " & _
               "HAVING COUNT(*) > 1 AND termination_date = '99999999' " & _
               " ) U " & _
               "ON P.Effective_Date <> U.effective_date and P.PPO_Code = U.PPO_Code and U.BLI_ID = P.BLI_ID  "
        x = ExecuteSQL2(mainQry, spErr, sqlRow)
'Stop
End If
'mainQry = "delete from " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers " & _
        " outer join [view_Secondary_" & STRCLIENT_CODE & "] on " & _
        "    " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.[effective_date] = [view_Secondary_" & STRCLIENT_CODE & "].effective_date " & _
        "AND " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.[termination_date] = [view_Secondary_" & STRCLIENT_CODE & "].termination_date " & _
        "AND " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.[ppo_code] = [view_Secondary_" & STRCLIENT_CODE & "].ppo_code " & _
        "AND " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers.[bli_id] = [view_secondary_ " & STRCLIENT_CODE & "].bli_id "

'x = ExecuteSQL2(mainQry, spErr, sqlRow)
        
'shConn.Execute "IF OBJECT_ID('[view_Secondary_" & STRCLIENT_CODE & "]', 'V') IS NOT NULL DROP VIEW [view_Secondary_" & STRCLIENT_CODE & "] "
            
'20170705 - end PSE de-dup logic


NewcntSecondary = 0
flgSecondaryIsZeroBackToPopulate = "N"
mainQry = "Select Count(BLI_key) As Total FROM " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers"
x = ExecuteSQL(mainQry, rscol, rsmodal)
NewcntSecondary = Trim(rscol(0, 0))

If NewcntSecondary = 0 Then
x = MsgBox("Secondary_EDI_Providers contains 0 records!" & vbCrLf & "Press Yes to ignore, No to return to Population of Secondary.", vbExclamation + vbYesNo)
                    If x = vbNo Then
                    'we need to go back to Population of Secondary to try errors again.
                    'Stop
                    flgSecondaryIsZeroBackToPopulate = "Y"
                    frmMain.Checky(6).Visible = False
                    frmMain.lblStep(6).ForeColor = QBColor(0)
                    frmMain.lblStep(6).FontBold = False
                    frmMain.lblStep(6).Caption = "Populate Secondary"
                    frmMain.Checky(15).Visible = False
                    frmMain.lblStep(15).ForeColor = QBColor(0)
                    frmMain.lblStep(15).FontBold = False
                    frmMain.lblStep(15).Caption = "Check for Data Errors"

                    mainQry = "Update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set Err_Type = '', Err_Resolution = ''"
                    x = ExecuteSQL(mainQry, rscol, rsmodal)



                    Exit Function

                    End If
End If
flgSecondaryIsZeroBackToPopulate = "N"
End Function
Function frmMain_Step_7_Done()

If flgIRoute = "Y" Then

    x = Step_Complete(7, "Combined External DB Lookup Complete")
        GoTo Combined_Done
Else

        If flgCheckExt = "Y" Then
        'not confirmed - ExternalLookup
            Call ExternalLookup
            'If Len(spErr) > 0 Then GoTo SP_SQL_Error
            x = Step_Complete(7, "External DB Lookup Complete - " & cntExternalDelete & " deletes" & vbCrLf & cntExternalNonPar & " to NonPar")
            x = UpdateReporter("ext_look='" & cntExternalDelete & " deletes',ext_NP='" & cntExternalNonPar & " NonPar'")
        Else
            x = Step_Complete(7, "No External DB Lookup Needed")
            x = UpdateReporter("ext_look='NA',ext_demo='NA',ext_NP='NA'")
        End If
End If
Combined_Done:
        DoEvents
        Screen.MousePointer = vbDefault
        'x = ShortDelay()
        Screen.MousePointer = vbHourglass

End Function

Function Count_of_EDI_Networks_and_Providers()

'20150309 - checking edi_networks_BLUE and edi_providers_BLUE if it's a BLUE file.
If UCase(STRCLIENT_CODE) = "ACS158" And flgPrePend_PRV = "BLUE_" Then
        mainQry = "Select Count(BLI_ID) As Total FROM " & STRCLIENT_CODE & ".dbo.EDI_Providers_BLUE"
        x = ExecuteSQL(mainQry, rscol, rsmodal)
        cntProviderB = Trim(rscol(0, 0))
        mainQry = "Select Count(BLI_ID) As Total FROM " & STRCLIENT_CODE & ".dbo.EDI_Networks_BLUE"
        x = ExecuteSQL(mainQry, rscol, rsmodal)
        cntNetworkB = Trim(rscol(0, 0))
Else
'20150309
        mainQry = "Select Count(BLI_ID) As Total FROM " & STRCLIENT_CODE & ".dbo.EDI_Providers"
        x = ExecuteSQL(mainQry, rscol, rsmodal)
        cntProviderB = Trim(rscol(0, 0))
        mainQry = "Select Count(BLI_ID) As Total FROM " & STRCLIENT_CODE & ".dbo.EDI_Networks"
        x = ExecuteSQL(mainQry, rscol, rsmodal)
        cntNetworkB = Trim(rscol(0, 0))
End If
End Function
Function Delete_from_Secondary_Special_Cases()
'djs - 20110712 - deleting the recs from secondary where key = '1657212STAGHOSP24216'
If STRCLIENT_CODE = "NCAS142" Then
    shConn.Execute "delete from " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers WHERE BLI_ID = '1657212STAGHOSP24216' "
End If

'djs - 20140113 - Update Secondary_EDI_Providers Set ppo_code = '' WHERE PPO_Code = 'THN' and [85_SSN_TIN] in ('391127163','390816818')
'20220524 - commented out per Kary's request
'If STRCLIENT_CODE = "PSE006" Then
'    shConn.Execute "Update " & STRCLIENT_CODE & ".dbo.Secondary_EDI_Providers Set ppo_code = '' WHERE PPO_Code = 'THN' and [85_SSN_TIN] in ('391127163','390816818')"
'End If
'
'20220524 - end

End Function
Function frmMain_Step_8_done()

'20150309 - checking edi_networks_BLUE and edi_providers_BLUE if it's a BLUE file.
If UCase(STRCLIENT_CODE) = "ACS158" And flgPrePend_PRV = "BLUE_" Then
        mainQry = "Select Count(BLI_ID) As Total FROM " & STRCLIENT_CODE & ".dbo.EDI_Providers_BLUE"
        x = ExecuteSQL(mainQry, rscol, rsmodal)
        cntProviderA = Trim(rscol(0, 0))
        mainQry = "Select Count(BLI_ID) As Total FROM " & STRCLIENT_CODE & ".dbo.EDI_Networks_BLUE"
        x = ExecuteSQL(mainQry, rscol, rsmodal)
        cntNetworkA = Trim(rscol(0, 0))
        cntProviderD = cntProviderA - cntProviderB
        cntNetworkD = cntNetworkA - cntNetworkB
        x = Step_Complete(8, cntProviderD & " records added to Client Providers and " & cntNetworkD & " records added to Client Networks")
        x = UpdateReporter("client_prv='" & cntProviderD & "',client_net='" & cntNetworkD & "'")
        DoEvents
        Screen.MousePointer = vbDefault
        'x = ShortDelay()
        Screen.MousePointer = vbHourglass
Else
        mainQry = "Select Count(BLI_ID) As Total FROM " & STRCLIENT_CODE & ".dbo.EDI_Providers"
        x = ExecuteSQL(mainQry, rscol, rsmodal)
        cntProviderA = Trim(rscol(0, 0))
        mainQry = "Select Count(BLI_ID) As Total FROM " & STRCLIENT_CODE & ".dbo.EDI_Networks"
        x = ExecuteSQL(mainQry, rscol, rsmodal)
        cntNetworkA = Trim(rscol(0, 0))
        cntProviderD = cntProviderA - cntProviderB
        cntNetworkD = cntNetworkA - cntNetworkB
        x = Step_Complete(8, cntProviderD & " records added to Client Providers and " & cntNetworkD & " records added to Client Networks")
        x = UpdateReporter("client_prv='" & cntProviderD & "',client_net='" & cntNetworkD & "'")
        DoEvents
        Screen.MousePointer = vbDefault
        'x = ShortDelay()
        Screen.MousePointer = vbHourglass
End If
End Function

Function frmMain_step_9_virtual_done()

        If flgNewKey = "Y" Then
            x = Step_Complete(9, "No update of VirtualNetwork because new BLI Key is used")
            x = UpdateReporter("virtual_net='New Key',virtual_prv='New Key'")
        Else
            mainQry = "Select Count(BLI_ID) As Total FROM VirtualNetwork.dbo.EDI_Providers"
            x = ExecuteSQL(mainQry, rscol, rsmodal)
            cntProviderB = Trim(rscol(0, 0))
            mainQry = "Select Count(BLI_ID) As Total FROM VirtualNetwork.dbo.EDI_Networks"
            x = ExecuteSQL(mainQry, rscol, rsmodal)
            cntNetworkB = Trim(rscol(0, 0))
            Call UpdateVirtual
            'If Len(spErr) > 0 Then GoTo SP_SQL_Error
            mainQry = "Select Count(BLI_ID) As Total FROM VirtualNetwork.dbo.EDI_Providers"
            x = ExecuteSQL(mainQry, rscol, rsmodal)
            cntProviderA = Trim(rscol(0, 0))
            mainQry = "Select Count(BLI_ID) As Total FROM VirtualNetwork.dbo.EDI_Networks"
            x = ExecuteSQL(mainQry, rscol, rsmodal)
            cntNetworkA = Trim(rscol(0, 0))
            cntProviderD = cntProviderA - cntProviderB
            cntNetworkD = cntNetworkA - cntNetworkB
            x = Step_Complete(9, cntProviderD & " records added to VirtualNetwork Providers and " & cntNetworkD & " records added to VirtualNetwork Networks")
            x = UpdateReporter("virtual_prv='" & cntProviderD & "',virtual_net='" & cntNetworkD & "'")
        End If
        DoEvents
        Screen.MousePointer = vbDefault
        'x = ShortDelay()
        Screen.MousePointer = vbHourglass

End Function

Function Update_Fee_Sched_Xref()

'20140929 - we still have it in UPIN for ACS158...
If UCase(STRCLIENT_CODE) = "ACS158" Then
    mainQry = "UPDATE o SET o.sched = f.fee_outbound_name, o.upin_number = '' " & _
        "FROM " & STRCLIENT_CODE & ".dbo.outbound_edi_providers o JOIN fee_xref f ON " & _
        "o.upin_number = f.fee_inbound_name and o.client_code = f.fee_client_code WHERE o.ppo_code = f.fee_ppo_code "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
Else
    mainQry = "UPDATE o SET o.sched = f.fee_outbound_name, o.upin_number = '' " & _
        "FROM " & STRCLIENT_CODE & ".dbo.outbound_edi_providers o JOIN fee_xref f ON " & _
        "o.sched =f.fee_inbound_name and o.client_code = f.fee_client_code WHERE o.ppo_code = f.fee_ppo_code "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
End If

'20141125 - for ACS
If UCase(STRCLIENT_CODE) = "ACS158" Then
Call Grandslam_Table_ACS158_PTTYPE

    mainQry = "UPDATE o SET o.Spec_Code = a.spec_code_out " & _
        "FROM " & STRCLIENT_CODE & ".dbo.outbound_edi_providers o JOIN " & STRCLIENT_CODE & ".dbo.ACS158_Spec_Xref a ON " & _
        "o.Spec_Code = a.spec_code_in WHERE o.ppo_code = a.ppo_code "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20240827 - add a check for unmatched Fee_Schedules

mainQry = "SELECT Count(o.sched) from " & STRCLIENT_CODE & ".dbo.outbound_EDI_Providers o " & _
          "where o.sched not in " & _
          "(select [Fee_Outbound_Name] " & _
          "from Fee_Xref F " & _
          "Where upper(f.Fee_Client_Code) = upper(o.Client_Code) " & _
          "and f.Fee_PPO_Code = o.PPO_Code) " & _
          "and o.PPO_Code <> '' "
'    x = ExecuteSQL(mainQry, rscol, rsmodal)
        x = ExecuteSQL(mainQry, rscol, rsmodal)

        If Trim(rscol(0, 0)) > 0 Then
            MsgBox "It appears you have unmatched Fee Schedule for " & STRCLIENT_CODE & ". " & vbCrLf & "" & vbCrLf & "Please let a dev know to update the export & database." & vbCrLf & "" & vbCrLf & "", vbOKOnly, "Client Reminder: " & STRCLIENT_CODE & " "
        End If
    '20170327 - 20161227 - reminder for Allegiance
    'If UCase(STRCLIENT_CODE) = "ALLEGIANCE" Then
'        MsgBox "It appears you have unmatched Fee Schedule for " & STRCLIENT_CODE & ". " & vbCrLf & "" & vbCrLf & "Please let a dev know to update the export & database." & vbCrLf & "" & vbCrLf & "", vbOKOnly, "Client Reminder: " & STRCLIENT_CODE & " "
    'End If
    '20170327 - 20161227 - end
    
End If
'20141125

'20240827 - end

'20141125 - maybe we dont need to wipe it out.
'20141030 - what if we've got UPIN values read in from the file that dont match anything - wipe them.
If UCase(STRCLIENT_CODE) = "ACS158" Then
'mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.outbound_edi_providers SET " & STRCLIENT_CODE & ".dbo.outbound_edi_providers.upin_number = '' "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
End If
'20141030 - end
End Function
Function Update_Claims_Dollars_no_routing()

        'gs - 10/2/2007
        ' mainQry = "select count(*) from (Select distinct spec_code, client_code, ppo_code FROM Outbound_EDI_Providers " & _
        '    "left JOIN Specialty_code ON Spec_Code = Spec_Inbound_Spec " & _
        '    "AND client_code = spec_client_code AND ppo_code = spec_ppo_code where spec_client_code is null) a where len(a.Spec_Code)<>0"

        ' gs - 10/2/2007 - REMOVED PPO CODE FROM THE TABLE

        'DJS - 20100205 - only do this if flag not set
        If flgPPO_Routing = "Y" Or flgPPO_Routing = "y" Then
        Else

        '20120628 - what is this, only update new rows!
        'DJS - 20091119 - Updating PPO_Xref in Claim_Dollars table in Client Database
        'SQL = "UPDATE a SET a.PPO_Xref =  b.Outbound_PPO_Code from " & STRCLIENT_CODE & ".dbo.Claim_Dollars a, Surehit.dbo.PPO_Xref  b Where a.PPO_Inbound = b.Inbound_PPo_code And a.Client = b.Client_Code"
        '20130122 - gerard says we dont need the claims_dollars - was a planvista thing.
        'shConn.Execute ("UPDATE a SET a.PPO_Xref =  b.Outbound_PPO_Code from CYP053.dbo.Claim_Dollars a inner join Surehit.dbo.PPO_Xref b on a.PPO_Inbound = b.Inbound_PPo_code and a.Client = b.Client_Code where a.filename = '" & inputFile & "' ")
        'x = ExecuteSQL2(SQL, spErr, sqlRow)

        'end DJS - 20091119

        End If
        'end djs - 20100217

End Function
Function MBA_UU_PPO()
'20130222
'20130719 - testing by not doing switch with JP Farley client
'20130719 - if
If UCase(STRCLIENT_CODE) = "MBA165" Then
        SQL = "Update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set PPO_Code = 'UOU' " & _
        "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_ssn_tin] in " & _
        "(select TIN from " & STRCLIENT_CODE & ".dbo.UOU) and " & _
        "(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.PPO_Code is null or " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.PPO_Code = '' or " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.PPO_Code = 'NONPAR') "
        x = ExecuteSQL2(SQL, spErr, sqlRow)
'20130719 - end if
End If
End Function
Function Percentage_of_PPO()
'20130222
'20130719 - testing by not doing switch with JP Farley client
'20130719 - if
'If UCase(STRCLIENT_CODE) = "MBA165" Then
'        SQL = "Update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set PPO_Code = '%OFSAVE' " & _
'        "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_ssn_tin] in " & _
'        "(select TIN from " & STRCLIENT_CODE & ".dbo.Percent_Save_PPO) and " & _
'        "(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.PPO_Code is null or " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.PPO_Code = '' or " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.PPO_Code = 'NONPAR') "
'        x = ExecuteSQL2(SQL, spErr, sqlRow)
'20130719 - end if
'End If
If UCase(STRCLIENT_CODE) = "MBA165" Then
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, a.Effective_Date, a.Termination_Date,  " & _
    "'%OFSAVE', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[85_SSN_TIN] in (select TIN from " & STRCLIENT_CODE & ".dbo.Percent_Save_PPO) " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'Stop
End If
End Function
Function Update_85_NPI_with_82_NPI()
'20130222
'20130719 - testing by not doing switch with JP Farley client
'20130719 - if

'20131120 - new, we want to blank the 82_NPI where we don't have a name
'20141017 - but not if ACS...
If UCase(STRCLIENT_CODE) = "ACS158" Then
'nothing
Else
        SQL = "Update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set [82_NPI] = '' " & _
        "where [82_first] = '' or [82_first] = ' ' or [82_first] is null "
        x = ExecuteSQL2(SQL, spErr, sqlRow)
End If '20141017
'20131120 - end

'20160114 - this shouldnt be just for JPFARLEY, but any VBA client (ran into trouble with Allegeant)
'If STRCLIENT_CODE <> "JPFARLEY" And STRCLIENT_CODE <> "jpfarley" Then
If UCase(flgClient_Export_Format) <> "VBA" Then

'20141023 - ACS - we want to keep that NPI as the 85_NPI.
If UCase(STRCLIENT_CODE) = "ACS158" Then
        SQL = "Update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set [85_NPI] = NPI " & _
        "where NPI <> '' and NPI is not null and ([85_NPI] = '' or [85_NPI] is null) "
        x = ExecuteSQL2(SQL, spErr, sqlRow)
End If
'20141023 - end

'20190830
If UCase(STRCLIENT_CODE) = "UNITEDAG" Then
        SQL = "Update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set [85_NPI] = NPI " & _
        "where NPI <> '' and NPI is not null and ([85_NPI] = '' or [85_NPI] is null) "
        x = ExecuteSQL2(SQL, spErr, sqlRow)
End If
'20190830 - end

'20190829 - we may want to do our DUP stuff here?
'Stop
'20190829 - end


'20220323 - we want to keep the 85_NPI value regardless of whether we are passing it.
'So if we assign the 85_NPI field regardless, then let the flag decide what gets put in the NPI field as we were doing we should be fine.
'we will have to test this when we do not have an 85 NPI and only an 82 NPI.

If UCase(flgExportBothNPIs) = "Y" Then
        SQL = "Update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set [85_NPI] = NPI "
        x = ExecuteSQL2(SQL, spErr, sqlRow)
End If
'20220323 - end

'20170322 - if flg85NPIflag is Y then we dont want to do this 82 NPI assignment
'but lets assign that to the 85_NPI for safe keeping
If UCase(flg85NPIflag) = "Y" Then
        'we will keep the NPI value as it is since its curretly the 85_NPI and move it to the 85_NPI field
        SQL = "Update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set [85_NPI] = NPI "
        x = ExecuteSQL2(SQL, spErr, sqlRow)
Else
        SQL = "Update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set NPI = [82_NPI] " & _
        "where [82_NPI] <> '' and [82_NPI] is not null "
        x = ExecuteSQL2(SQL, spErr, sqlRow)
End If
'20170322 - end if

'20130719 - end if
End If
End Function
Function External_CAP027_Database_Specs_on_import()
'we changed this to outbound
'20130805 - lets keeps the same names that we use for GOV'T NPI
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

'20130815 - BLI_ID match
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Beechstreet_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct BLI_ID from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where (spec_code is null or spec_code = '' or spec_code = ' ') "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 CAP027.dbo.All_Providers.[prv_spec1], CAP027.dbo.All_Providers.prv_eff_date  " & _
          "from CAP027.dbo.All_Providers " & _
          "where CAP027.dbo.All_Providers.prv_prov_id = '" & GOVTIN(0) & "' " & _
          "and CAP027.dbo.All_Providers.[prv_spec1] is not null and CAP027.dbo.All_Providers.[prv_spec1] <> '' and CAP027.dbo.All_Providers.[prv_spec1] <> ' ' "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_id] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
'          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_id] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20130815 - end BLI_ID match

'20130815 - Tin, last, first, Addr
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Beechstreet_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[82_lAST_ORG],5), " & _
          "left(inbound_EDI_Providers.[82_FIRST], 1), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where (spec_code is null or spec_code = '' or spec_code = ' ') "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 CAP027.dbo.All_Providers.[prv_spec1], CAP027.dbo.All_Providers.[prv_eff_date] " & _
          "from CAP027.dbo.All_Providers " & _
          "where CAP027.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(CAP027.dbo.All_Providers.[prv_last_name], 5) = '" & GOVTIN(1) & "' and " & _
          "left(CAP027.dbo.All_Providers.[prv_first_name], 1) = '" & GOVTIN(2) & "' and " & _
          "left(CAP027.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(3) & "' " & _
          "and CAP027.dbo.All_Providers.[prv_spec1] is not null and CAP027.dbo.All_Providers.[prv_spec1] <> '' and CAP027.dbo.All_Providers.[prv_spec1] <> ' '"

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = CAP027.dbo.All_Providers.[prv_spec1] " & _

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "', " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.effective_date = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
"Left(inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
"left(inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
"left(inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(3) & "' AND " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If

GOVTIN.MoveNext
Wend
'20130815 - end Tin, last, first, Addr

'20130815 - Tin, first, last, FA_Addr
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Beechstreet_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[82_lAST_ORG],5), " & _
          "left(inbound_EDI_Providers.[82_FIRST], 1), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1_FA], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where spec_code is null or spec_code = ''"
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 CAP027.dbo.All_Providers.[prv_spec1], CAP027.dbo.All_Providers.[prv_eff_date] " & _
          "from CAP027.dbo.All_Providers " & _
          "where CAP027.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(CAP027.dbo.All_Providers.[prv_last_name], 5) = '" & GOVTIN(1) & "' and " & _
          "left(CAP027.dbo.All_Providers.[prv_first_name], 1) = '" & GOVTIN(2) & "' and " & _
          "left(CAP027.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(3) & "' " & _
          "and CAP027.dbo.All_Providers.[prv_spec1] is not null and CAP027.dbo.All_Providers.[prv_spec1] <> '' and CAP027.dbo.All_Providers.[prv_spec1] <> ' ' "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = CAP027.dbo.All_Providers.[prv_spec1] " & _
'this
mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
"Left(inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
"left(inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
"left(inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(3) & "' AND " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = CAP027.dbo.All_Providers.PRV_TIN AND " & _
"Left(inbound_EDI_Providers.[82_lAST_ORG],5) = left(CAP027.dbo.All_Providers.PRV_LAST_NAME, 5) AND " & _
"left(inbound_EDI_Providers.[82_FIRST], 1) = left(CAP027.dbo.All_Providers.PRV_FIRST_NAME, 1) AND " & _
"left(inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = left(CAP027.dbo.All_Providers.PRV_Addr1, 10) AND " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If

GOVTIN.MoveNext
Wend
'20130815 - end Tin, first, last, FA_Addr

'20130815 - end Tin, Office, Addr
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Beechstreet_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[85_lAST_ORG],10), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where spec_code is null or spec_code = ''"
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars

mainQry = "select top 1 CAP027.dbo.All_Providers.[prv_spec1], CAP027.dbo.All_Providers.[prv_eff_date] " & _
          "from CAP027.dbo.All_Providers " & _
          "where CAP027.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(CAP027.dbo.All_Providers.[prv_fac/off_name], 10) = '" & GOVTIN(1) & "' and " & _
          "left(CAP027.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(2) & "' " & _
          "and CAP027.dbo.All_Providers.[prv_spec1] is not null and CAP027.dbo.All_Providers.[prv_spec1] <> '' and CAP027.dbo.All_Providers.[prv_spec1] <> ' ' "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = CAP027.dbo.All_Providers.[prv_spec1] " & _

'this one didnt work
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
'"where inbound_EDI_Providers.[85_SSN_TIN] = CAP027.dbo.All_Providers.PRV_TIN AND " & _
'"Left(inbound_EDI_Providers.[85_last_ORG],10) = left(CAP027.dbo.All_Providers.[PRV_fac/off_NAME], 10) and " & _
'"Left(inbound_EDI_Providers.[ZP4_Addr1],10) = left(CAP027.dbo.All_Providers.[Prv_Addr1], 10) and " & _
'"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
"Left(inbound_EDI_Providers.[85_last_ORG],10) = '" & GOVTIN(1) & "' and " & _
"Left(inbound_EDI_Providers.[ZP4_Addr1],10) = '" & GOVTIN(2) & "' and " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If

GOVTIN.MoveNext
Wend
'20130815 - end Tin, Office, Addr

'20130815 - Tin, Office, Addr_FA
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Beechstreet_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[85_lAST_ORG],10), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1_FA], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where spec_code is null or spec_code = ''"
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars

mainQry = "select top 1 CAP027.dbo.All_Providers.[prv_spec1], CAP027.dbo.All_Providers.[prv_eff_date] " & _
          "from CAP027.dbo.All_Providers " & _
          "where CAP027.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(CAP027.dbo.All_Providers.[prv_fac/off_name], 10) = '" & GOVTIN(1) & "' and " & _
          "left(CAP027.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(2) & "' " & _
          "and CAP027.dbo.All_Providers.[prv_spec1] is not null and CAP027.dbo.All_Providers.[prv_spec1] <> '' and CAP027.dbo.All_Providers.[prv_spec1] <> ' ' "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = CAP027.dbo.All_Providers.[prv_spec1] " & _

'this one didnt work
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
'"where inbound_EDI_Providers.[85_SSN_TIN] = CAP027.dbo.All_Providers.PRV_TIN AND " & _
'"Left(inbound_EDI_Providers.[85_last_ORG],10) = left(CAP027.dbo.All_Providers.[PRV_fac/off_NAME], 10) and " & _
'"Left(inbound_EDI_Providers.[ZP4_Addr1],10) = left(CAP027.dbo.All_Providers.[Prv_Addr1], 10) and " & _
'"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
"Left(inbound_EDI_Providers.[85_last_ORG],10) = '" & GOVTIN(1) & "' and " & _
"Left(inbound_EDI_Providers.[ZP4_Addr1_FA],10) = '" & GOVTIN(2) & "' and " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If

GOVTIN.MoveNext
Wend
'this loops and gets the values from our external table again, is there a way to make it not do that?
'20130815 - end Tin, Office, Addr_FA


'20130815 - NPI = NPI checking
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Beechstreet_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
'mainQry = "select NPI from " & STRCLIENT_CODE & ".dbo.outbound_edi_providers "
mainQry = "select distinct NPI from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where spec_code is null or spec_code = ''"
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 CAP027.dbo.All_Providers.[prv_spec1], CAP027.dbo.All_Providers.[prv_eff_date] " & _
          "from CAP027.dbo.All_Providers " & _
          "where CAP027.dbo.All_Providers.prv_npi = '" & GOVTIN(0) & "' " & _
          "and CAP027.dbo.All_Providers.[prv_spec1] is not null and CAP027.dbo.All_Providers.[prv_spec1] <> '' and CAP027.dbo.All_Providers.[prv_spec1] <> ' ' "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[NPI] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20130815 - end NPI = NPI checking
End Function
Function External_CAP027_Database_Specs_on_import_2()
'we changed this to outbound
'20130805 - lets keeps the same names that we use for GOV'T NPI
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

'20140428
Call Save_Original_Spec_027

'20130815 - BLI_ID match
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Beechstreet_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct BLI_ID from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where (spec_code is null or spec_code = '' or spec_code = ' ') "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 CAP027.dbo.All_Providers.[prv_spec2], CAP027.dbo.All_Providers.prv_eff_date  " & _
          "from CAP027.dbo.All_Providers " & _
          "where CAP027.dbo.All_Providers.prv_prov_id = '" & GOVTIN(0) & "' " & _
          "and CAP027.dbo.All_Providers.[prv_spec2] is not null and CAP027.dbo.All_Providers.[prv_spec2] <> '' and CAP027.dbo.All_Providers.[prv_spec2] <> ' ' "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_id] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
'          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_id] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20130815 - end BLI_ID match

'20130815 - Tin, last, first, Addr
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Beechstreet_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[82_lAST_ORG],5), " & _
          "left(inbound_EDI_Providers.[82_FIRST], 1), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where (spec_code is null or spec_code = '' or spec_code = ' ') "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 CAP027.dbo.All_Providers.[prv_spec2], CAP027.dbo.All_Providers.[prv_eff_date] " & _
          "from CAP027.dbo.All_Providers " & _
          "where CAP027.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(CAP027.dbo.All_Providers.[prv_last_name], 5) = '" & GOVTIN(1) & "' and " & _
          "left(CAP027.dbo.All_Providers.[prv_first_name], 1) = '" & GOVTIN(2) & "' and " & _
          "left(CAP027.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(3) & "' " & _
          "and CAP027.dbo.All_Providers.[prv_spec2] is not null and CAP027.dbo.All_Providers.[prv_spec2] <> '' and CAP027.dbo.All_Providers.[prv_spec2] <> ' '"

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = CAP027.dbo.All_Providers.[prv_spec2] " & _

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "', " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.effective_date = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
"Left(inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
"left(inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
"left(inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(3) & "' AND " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If

GOVTIN.MoveNext
Wend
'20130815 - end Tin, last, first, Addr

'20130815 - Tin, first, last, FA_Addr
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Beechstreet_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[82_lAST_ORG],5), " & _
          "left(inbound_EDI_Providers.[82_FIRST], 1), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1_FA], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where spec_code is null or spec_code = ''"
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 CAP027.dbo.All_Providers.[prv_spec2], CAP027.dbo.All_Providers.[prv_eff_date] " & _
          "from CAP027.dbo.All_Providers " & _
          "where CAP027.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(CAP027.dbo.All_Providers.[prv_last_name], 5) = '" & GOVTIN(1) & "' and " & _
          "left(CAP027.dbo.All_Providers.[prv_first_name], 1) = '" & GOVTIN(2) & "' and " & _
          "left(CAP027.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(3) & "' " & _
          "and CAP027.dbo.All_Providers.[prv_spec2] is not null and CAP027.dbo.All_Providers.[prv_spec2] <> '' and CAP027.dbo.All_Providers.[prv_spec2] <> ' ' "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = CAP027.dbo.All_Providers.[prv_spec2] " & _
'this
mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
"Left(inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
"left(inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
"left(inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(3) & "' AND " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = CAP027.dbo.All_Providers.PRV_TIN AND " & _
"Left(inbound_EDI_Providers.[82_lAST_ORG],5) = left(CAP027.dbo.All_Providers.PRV_LAST_NAME, 5) AND " & _
"left(inbound_EDI_Providers.[82_FIRST], 1) = left(CAP027.dbo.All_Providers.PRV_FIRST_NAME, 1) AND " & _
"left(inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = left(CAP027.dbo.All_Providers.PRV_Addr1, 10) AND " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If

GOVTIN.MoveNext
Wend
'20130815 - end Tin, first, last, FA_Addr

'20130815 - end Tin, Office, Addr
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Beechstreet_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[85_lAST_ORG],10), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where spec_code is null or spec_code = ''"
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars

mainQry = "select top 1 CAP027.dbo.All_Providers.[prv_spec2], CAP027.dbo.All_Providers.[prv_eff_date] " & _
          "from CAP027.dbo.All_Providers " & _
          "where CAP027.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(CAP027.dbo.All_Providers.[prv_fac/off_name], 10) = '" & GOVTIN(1) & "' and " & _
          "left(CAP027.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(2) & "' " & _
          "and CAP027.dbo.All_Providers.[prv_spec2] is not null and CAP027.dbo.All_Providers.[prv_spec2] <> '' and CAP027.dbo.All_Providers.[prv_spec2] <> ' ' "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = CAP027.dbo.All_Providers.[prv_spec2] " & _

'this one didnt work
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
'"where inbound_EDI_Providers.[85_SSN_TIN] = CAP027.dbo.All_Providers.PRV_TIN AND " & _
'"Left(inbound_EDI_Providers.[85_last_ORG],10) = left(CAP027.dbo.All_Providers.[PRV_fac/off_NAME], 10) and " & _
'"Left(inbound_EDI_Providers.[ZP4_Addr1],10) = left(CAP027.dbo.All_Providers.[Prv_Addr1], 10) and " & _
'"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
"Left(inbound_EDI_Providers.[85_last_ORG],10) = '" & GOVTIN(1) & "' and " & _
"Left(inbound_EDI_Providers.[ZP4_Addr1],10) = '" & GOVTIN(2) & "' and " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If

GOVTIN.MoveNext
Wend
'20130815 - end Tin, Office, Addr

'20130815 - Tin, Office, Addr_FA
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Beechstreet_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[85_lAST_ORG],10), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1_FA], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where spec_code is null or spec_code = ''"
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars

mainQry = "select top 1 CAP027.dbo.All_Providers.[prv_spec2], CAP027.dbo.All_Providers.[prv_eff_date] " & _
          "from CAP027.dbo.All_Providers " & _
          "where CAP027.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(CAP027.dbo.All_Providers.[prv_fac/off_name], 10) = '" & GOVTIN(1) & "' and " & _
          "left(CAP027.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(2) & "' " & _
          "and CAP027.dbo.All_Providers.[prv_spec2] is not null and CAP027.dbo.All_Providers.[prv_spec2] <> '' and CAP027.dbo.All_Providers.[prv_spec2] <> ' ' "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = CAP027.dbo.All_Providers.[prv_spec2] " & _

'this one didnt work
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
'"where inbound_EDI_Providers.[85_SSN_TIN] = CAP027.dbo.All_Providers.PRV_TIN AND " & _
'"Left(inbound_EDI_Providers.[85_last_ORG],10) = left(CAP027.dbo.All_Providers.[PRV_fac/off_NAME], 10) and " & _
'"Left(inbound_EDI_Providers.[ZP4_Addr1],10) = left(CAP027.dbo.All_Providers.[Prv_Addr1], 10) and " & _
'"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
"Left(inbound_EDI_Providers.[85_last_ORG],10) = '" & GOVTIN(1) & "' and " & _
"Left(inbound_EDI_Providers.[ZP4_Addr1_FA],10) = '" & GOVTIN(2) & "' and " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If

GOVTIN.MoveNext
Wend
'this loops and gets the values from our external table again, is there a way to make it not do that?
'20130815 - end Tin, Office, Addr_FA


'20130815 - NPI = NPI checking
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Beechstreet_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
'mainQry = "select NPI from " & STRCLIENT_CODE & ".dbo.outbound_edi_providers "
mainQry = "select distinct NPI from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where spec_code is null or spec_code = ''"
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 CAP027.dbo.All_Providers.[prv_spec2], CAP027.dbo.All_Providers.[prv_eff_date] " & _
          "from CAP027.dbo.All_Providers " & _
          "where CAP027.dbo.All_Providers.prv_npi = '" & GOVTIN(0) & "' " & _
          "and CAP027.dbo.All_Providers.[prv_spec2] is not null and CAP027.dbo.All_Providers.[prv_spec2] <> '' and CAP027.dbo.All_Providers.[prv_spec2] <> ' ' "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[NPI] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20130815 - end NPI = NPI checking
End Function
Function Save_Original_Spec_027()
    mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[sub_entity_code] = " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code], " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' " & _
    "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] in('011','037') "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
End Function
Function Move_Original_Spec_027()
    mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[sub_entity_code] " & _
    "where (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = ' ' or " & _
    " " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' ) " & _
    " and " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[sub_entity_code] in('011','037') "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
End Function
Function External_MUL027_Database_Specs_on_import()
'we changed this to outbound
'20130805 - lets keeps the same names that we use for GOV'T NPI
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

'20130815 - BLI = bli id
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Multiplan_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct BLI_ID from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where spec_code is null or spec_code = ''"
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 MUL027.dbo.All_Providers.[prv_spec1], MUL027.dbo.All_Providers.[prv_eff_date] " & _
          "from MUL027.dbo.All_Providers " & _
          "where MUL027.dbo.All_Providers.prv_prov_id = '" & GOVTIN(0) & "' " & _
          "and MUL027.dbo.All_Providers.[prv_spec1] is not null and MUL027.dbo.All_Providers.[prv_spec1] <> '' and MUL027.dbo.All_Providers.[prv_spec1] <> ' ' "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_id] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20130815 - end BLI = bli id

'20130815 - Tin, first, last, Addr1
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Multiplan_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[82_lAST_ORG],5), " & _
          "left(inbound_EDI_Providers.[82_FIRST], 1), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where spec_code is null or spec_code = ''"
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 MUL027.dbo.All_Providers.[prv_spec1], MUL027.dbo.All_Providers.[prv_eff_date] " & _
          "from MUL027.dbo.All_Providers " & _
          "where MUL027.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(MUL027.dbo.All_Providers.[prv_last_name], 5) = '" & GOVTIN(1) & "' and " & _
          "left(MUL027.dbo.All_Providers.[prv_first_name], 1) = '" & GOVTIN(2) & "' and " & _
          "left(MUL027.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(3) & "' " & _
          "and MUL027.dbo.All_Providers.[prv_spec1] is not null and MUL027.dbo.All_Providers.[prv_spec1] <> '' and MUL027.dbo.All_Providers.[prv_spec1] <> ' '  "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = MUL027.dbo.All_Providers.[prv_spec1] " & _

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "'AND " & _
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
Call Multiplan_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[82_lAST_ORG],5), " & _
          "left(inbound_EDI_Providers.[82_FIRST], 1), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1_FA], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where spec_code is null or spec_code = ''"
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 MUL027.dbo.All_Providers.[prv_spec1], MUL027.dbo.All_Providers.[prv_eff_date] " & _
          "from MUL027.dbo.All_Providers " & _
          "where MUL027.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(MUL027.dbo.All_Providers.[prv_last_name], 5) = '" & GOVTIN(1) & "' and " & _
          "left(MUL027.dbo.All_Providers.[prv_first_name], 1) = '" & GOVTIN(2) & "' and " & _
          "left(MUL027.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(3) & "' " & _
          "and MUL027.dbo.All_Providers.[prv_spec1] is not null and MUL027.dbo.All_Providers.[prv_spec1] <> '' and MUL027.dbo.All_Providers.[prv_spec1] <> ' ' "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = MUL027.dbo.All_Providers.[prv_spec1] " & _

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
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

'20130815 - Tin, office, Addr1
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Multiplan_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[85_lAST_ORG],10), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where spec_code is null or spec_code = ''"
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars

mainQry = "select top 1 MUL027.dbo.All_Providers.[prv_spec1], MUL027.dbo.All_Providers.[prv_eff_date] " & _
          "from MUL027.dbo.All_Providers " & _
          "where MUL027.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(MUL027.dbo.All_Providers.[prv_fac/off_name], 10) = '" & GOVTIN(1) & "' and " & _
          "left(MUL027.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(2) & "' " & _
          "and MUL027.dbo.All_Providers.[prv_spec1] is not null and MUL027.dbo.All_Providers.[prv_spec1] <> '' and MUL027.dbo.All_Providers.[prv_spec1] <> ' '  "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = MUL027.dbo.All_Providers.[prv_spec1] " & _

'this one didnt work
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
'"where inbound_EDI_Providers.[85_SSN_TIN] = MUL027.dbo.All_Providers.PRV_TIN AND " & _
'"Left(inbound_EDI_Providers.[85_last_ORG],10) = left(MUL027.dbo.All_Providers.[PRV_fac/off_NAME], 10) and " & _
'"Left(inbound_EDI_Providers.[ZP4_Addr1],10) = left(MUL027.dbo.All_Providers.[Prv_Addr1], 10) and " & _
'"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
"Left(inbound_EDI_Providers.[85_last_ORG],10) = '" & GOVTIN(1) & "' and " & _
"Left(inbound_EDI_Providers.[ZP4_Addr1],10) = '" & GOVTIN(2) & "' and " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
'          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_id] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20130815 - Tin, office, Addr1

'20130815 - Tin, office, Addr1_FA
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Multiplan_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[85_lAST_ORG],10), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1_FA], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where spec_code is null or spec_code = ''"
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars

mainQry = "select top 1 MUL027.dbo.All_Providers.[prv_spec1], MUL027.dbo.All_Providers.[prv_eff_date] " & _
          "from MUL027.dbo.All_Providers " & _
          "where MUL027.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(MUL027.dbo.All_Providers.[prv_fac/off_name], 10) = '" & GOVTIN(1) & "' and " & _
          "left(MUL027.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(2) & "' " & _
          "and MUL027.dbo.All_Providers.[prv_spec1] is not null and MUL027.dbo.All_Providers.[prv_spec1] <> '' and MUL027.dbo.All_Providers.[prv_spec1] <> ' '  "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = MUL027.dbo.All_Providers.[prv_spec1] " & _

'this one didnt work
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
'"where inbound_EDI_Providers.[85_SSN_TIN] = MUL027.dbo.All_Providers.PRV_TIN AND " & _
'"Left(inbound_EDI_Providers.[85_last_ORG],10) = left(MUL027.dbo.All_Providers.[PRV_fac/off_NAME], 10) and " & _
'"Left(inbound_EDI_Providers.[ZP4_Addr1],10) = left(MUL027.dbo.All_Providers.[Prv_Addr1], 10) and " & _
'"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
"Left(inbound_EDI_Providers.[85_last_ORG],10) = '" & GOVTIN(1) & "' and " & _
"Left(inbound_EDI_Providers.[ZP4_Addr1_FA],10) = '" & GOVTIN(2) & "' and " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
'          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_id] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20130815 - end Tin, office, Addr1_FA

'20130815 - NPI = NPI
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Multiplan_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
'mainQry = "select NPI from " & STRCLIENT_CODE & ".dbo.outbound_edi_providers "
mainQry = "select distinct NPI from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where spec_code is null or spec_code = ''"
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 MUL027.dbo.All_Providers.[prv_spec1], MUL027.dbo.All_Providers.[prv_eff_date] " & _
          "from MUL027.dbo.All_Providers " & _
          "where MUL027.dbo.All_Providers.prv_npi = '" & GOVTIN(0) & "' " & _
          "and MUL027.dbo.All_Providers.[prv_spec1] is not null and MUL027.dbo.All_Providers.[prv_spec1] <> '' and MUL027.dbo.All_Providers.[prv_spec1] <> ' '  "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[NPI] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20130815 - end NPI = NPI
End Function
Function External_MUL027_Database_Specs_on_import_2()
'we changed this to outbound
'20130805 - lets keeps the same names that we use for GOV'T NPI
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

'20140429
Call Save_Original_Spec_027

'20130815 - BLI = bli id
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Multiplan_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct BLI_ID from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where spec_code is null or spec_code = ''"
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 MUL027.dbo.All_Providers.[prv_spec2], MUL027.dbo.All_Providers.[prv_eff_date] " & _
          "from MUL027.dbo.All_Providers " & _
          "where MUL027.dbo.All_Providers.prv_prov_id = '" & GOVTIN(0) & "' " & _
          "and MUL027.dbo.All_Providers.[prv_spec2] is not null and MUL027.dbo.All_Providers.[prv_spec2] <> '' and MUL027.dbo.All_Providers.[prv_spec2] <> ' ' "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_id] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20130815 - end BLI = bli id

'20130815 - Tin, first, last, Addr1
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Multiplan_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[82_lAST_ORG],5), " & _
          "left(inbound_EDI_Providers.[82_FIRST], 1), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where spec_code is null or spec_code = ''"
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 MUL027.dbo.All_Providers.[prv_spec2], MUL027.dbo.All_Providers.[prv_eff_date] " & _
          "from MUL027.dbo.All_Providers " & _
          "where MUL027.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(MUL027.dbo.All_Providers.[prv_last_name], 5) = '" & GOVTIN(1) & "' and " & _
          "left(MUL027.dbo.All_Providers.[prv_first_name], 1) = '" & GOVTIN(2) & "' and " & _
          "left(MUL027.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(3) & "' " & _
          "and MUL027.dbo.All_Providers.[prv_spec2] is not null and MUL027.dbo.All_Providers.[prv_spec2] <> '' and MUL027.dbo.All_Providers.[prv_spec2] <> ' '  "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = MUL027.dbo.All_Providers.[prv_spec2] " & _

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "'AND " & _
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
Call Multiplan_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[82_lAST_ORG],5), " & _
          "left(inbound_EDI_Providers.[82_FIRST], 1), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1_FA], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where spec_code is null or spec_code = ''"
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 MUL027.dbo.All_Providers.[prv_spec2], MUL027.dbo.All_Providers.[prv_eff_date] " & _
          "from MUL027.dbo.All_Providers " & _
          "where MUL027.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(MUL027.dbo.All_Providers.[prv_last_name], 5) = '" & GOVTIN(1) & "' and " & _
          "left(MUL027.dbo.All_Providers.[prv_first_name], 1) = '" & GOVTIN(2) & "' and " & _
          "left(MUL027.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(3) & "' " & _
          "and MUL027.dbo.All_Providers.[prv_spec2] is not null and MUL027.dbo.All_Providers.[prv_spec2] <> '' and MUL027.dbo.All_Providers.[prv_spec2] <> ' ' "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = MUL027.dbo.All_Providers.[prv_spec2] " & _

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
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

'20130815 - Tin, office, Addr1
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Multiplan_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[85_lAST_ORG],10), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where spec_code is null or spec_code = ''"
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars

mainQry = "select top 1 MUL027.dbo.All_Providers.[prv_spec2], MUL027.dbo.All_Providers.[prv_eff_date] " & _
          "from MUL027.dbo.All_Providers " & _
          "where MUL027.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(MUL027.dbo.All_Providers.[prv_fac/off_name], 10) = '" & GOVTIN(1) & "' and " & _
          "left(MUL027.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(2) & "' " & _
          "and MUL027.dbo.All_Providers.[prv_spec2] is not null and MUL027.dbo.All_Providers.[prv_spec2] <> '' and MUL027.dbo.All_Providers.[prv_spec2] <> ' '  "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = MUL027.dbo.All_Providers.[prv_spec2] " & _

'this one didnt work
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
'"where inbound_EDI_Providers.[85_SSN_TIN] = MUL027.dbo.All_Providers.PRV_TIN AND " & _
'"Left(inbound_EDI_Providers.[85_last_ORG],10) = left(MUL027.dbo.All_Providers.[PRV_fac/off_NAME], 10) and " & _
'"Left(inbound_EDI_Providers.[ZP4_Addr1],10) = left(MUL027.dbo.All_Providers.[Prv_Addr1], 10) and " & _
'"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
"Left(inbound_EDI_Providers.[85_last_ORG],10) = '" & GOVTIN(1) & "' and " & _
"Left(inbound_EDI_Providers.[ZP4_Addr1],10) = '" & GOVTIN(2) & "' and " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
'          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_id] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20130815 - Tin, office, Addr1

'20130815 - Tin, office, Addr1_FA
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Multiplan_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[85_lAST_ORG],10), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1_FA], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where spec_code is null or spec_code = ''"
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars

mainQry = "select top 1 MUL027.dbo.All_Providers.[prv_spec2], MUL027.dbo.All_Providers.[prv_eff_date] " & _
          "from MUL027.dbo.All_Providers " & _
          "where MUL027.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(MUL027.dbo.All_Providers.[prv_fac/off_name], 10) = '" & GOVTIN(1) & "' and " & _
          "left(MUL027.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(2) & "' " & _
          "and MUL027.dbo.All_Providers.[prv_spec2] is not null and MUL027.dbo.All_Providers.[prv_spec2] <> '' and MUL027.dbo.All_Providers.[prv_spec2] <> ' '  "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = MUL027.dbo.All_Providers.[prv_spec2] " & _

'this one didnt work
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
'"where inbound_EDI_Providers.[85_SSN_TIN] = MUL027.dbo.All_Providers.PRV_TIN AND " & _
'"Left(inbound_EDI_Providers.[85_last_ORG],10) = left(MUL027.dbo.All_Providers.[PRV_fac/off_NAME], 10) and " & _
'"Left(inbound_EDI_Providers.[ZP4_Addr1],10) = left(MUL027.dbo.All_Providers.[Prv_Addr1], 10) and " & _
'"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
"Left(inbound_EDI_Providers.[85_last_ORG],10) = '" & GOVTIN(1) & "' and " & _
"Left(inbound_EDI_Providers.[ZP4_Addr1_FA],10) = '" & GOVTIN(2) & "' and " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
'          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_id] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20130815 - end Tin, office, Addr1_FA

'20130815 - NPI = NPI
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Multiplan_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
'mainQry = "select NPI from " & STRCLIENT_CODE & ".dbo.outbound_edi_providers "
mainQry = "select distinct NPI from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where spec_code is null or spec_code = ''"
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 MUL027.dbo.All_Providers.[prv_spec2], MUL027.dbo.All_Providers.[prv_eff_date] " & _
          "from MUL027.dbo.All_Providers " & _
          "where MUL027.dbo.All_Providers.prv_npi = '" & GOVTIN(0) & "' " & _
          "and MUL027.dbo.All_Providers.[prv_spec2] is not null and MUL027.dbo.All_Providers.[prv_spec2] <> '' and MUL027.dbo.All_Providers.[prv_spec2] <> ' '  "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[NPI] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20130815 - end NPI = NPI
End Function
Function External_PHCS027_Database_Specs_on_import()
'we changed this to outbound
'20130805 - lets keeps the same names that we use for GOV'T NPI
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

'20130815 - BLI = bli id
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call PHCS_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct BLI_ID from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where spec_code is null or spec_code = ''"
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 PHC027.dbo.All_Providers.[prv_spec1], PHC027.dbo.All_Providers.[prv_eff_date] " & _
          "from PHC027.dbo.All_Providers " & _
          "where PHC027.dbo.All_Providers.prv_prov_id = '" & GOVTIN(0) & "' " & _
          "and PHC027.dbo.All_Providers.[prv_spec1] is not null and PHC027.dbo.All_Providers.[prv_spec1] <> '' and PHC027.dbo.All_Providers.[prv_spec1] <> ' '  "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_id] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20130815 - end BLI = bli id

'20130815 - Tin, first, last, Addr1
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call PHCS_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[82_lAST_ORG],5), " & _
          "left(inbound_EDI_Providers.[82_FIRST], 1), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where spec_code is null or spec_code = ''"
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 PHC027.dbo.All_Providers.[prv_spec1], PHC027.dbo.All_Providers.[prv_eff_date] " & _
          "from PHC027.dbo.All_Providers " & _
          "where PHC027.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(PHC027.dbo.All_Providers.[prv_last_name], 5) = '" & GOVTIN(1) & "' and " & _
          "left(PHC027.dbo.All_Providers.[prv_first_name], 1) = '" & GOVTIN(2) & "' and " & _
          "left(PHC027.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(3) & "' " & _
          "and PHC027.dbo.All_Providers.[prv_spec1] is not null and PHC027.dbo.All_Providers.[prv_spec1] <> '' and PHC027.dbo.All_Providers.[prv_spec1] <> ' '  "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = PHC027.dbo.All_Providers.[prv_spec1] " & _

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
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
Call PHCS_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[82_lAST_ORG],5), " & _
          "left(inbound_EDI_Providers.[82_FIRST], 1), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1_FA], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where spec_code is null or spec_code = ''"
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 PHC027.dbo.All_Providers.[prv_spec1], PHC027.dbo.All_Providers.[prv_eff_date] " & _
          "from PHC027.dbo.All_Providers " & _
          "where PHC027.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(PHC027.dbo.All_Providers.[prv_last_name], 5) = '" & GOVTIN(1) & "' and " & _
          "left(PHC027.dbo.All_Providers.[prv_first_name], 1) = '" & GOVTIN(2) & "' and " & _
          "left(PHC027.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(3) & "' " & _
          "and PHC027.dbo.All_Providers.[prv_spec1] is not null and PHC027.dbo.All_Providers.[prv_spec1] <> '' and PHC027.dbo.All_Providers.[prv_spec1] <> ' '  "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = PHC027.dbo.All_Providers.[prv_spec1] " & _

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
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

'20130815 - Tin, office, Addr1
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call PHCS_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[85_lAST_ORG],10), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where spec_code is null or spec_code = ''"
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars

mainQry = "select top 1 PHC027.dbo.All_Providers.[prv_spec1], PHC027.dbo.All_Providers.[prv_eff_date] " & _
          "from PHC027.dbo.All_Providers " & _
          "where PHC027.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(PHC027.dbo.All_Providers.[prv_fac/off_name], 10) = '" & GOVTIN(1) & "' and " & _
          "left(PHC027.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(2) & "' " & _
          "and PHC027.dbo.All_Providers.[prv_spec1] is not null and PHC027.dbo.All_Providers.[prv_spec1] <> '' and PHC027.dbo.All_Providers.[prv_spec1] <> ' '  "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = PHC027.dbo.All_Providers.[prv_spec1] " & _

'this one didnt work
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
'"where inbound_EDI_Providers.[85_SSN_TIN] = PHC027.dbo.All_Providers.PRV_TIN AND " & _
'"Left(inbound_EDI_Providers.[85_last_ORG],10) = left(PHC027.dbo.All_Providers.[PRV_fac/off_NAME], 10) and " & _
'"Left(inbound_EDI_Providers.[ZP4_Addr1],10) = left(PHC027.dbo.All_Providers.[Prv_Addr1], 10) and " & _
'"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
"Left(inbound_EDI_Providers.[85_last_ORG],10) = '" & GOVTIN(1) & "' and " & _
"Left(inbound_EDI_Providers.[ZP4_Addr1],10) = '" & GOVTIN(2) & "' and " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
'          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_id] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20130815 - Tin, office, Addr1

'20130815 - Tin, office, Addr1_FA
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call PHCS_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[85_lAST_ORG],10), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1_FA], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where spec_code is null or spec_code = ''"
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars

mainQry = "select top 1 PHC027.dbo.All_Providers.[prv_spec1], PHC027.dbo.All_Providers.[prv_eff_date] " & _
          "from PHC027.dbo.All_Providers " & _
          "where PHC027.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(PHC027.dbo.All_Providers.[prv_fac/off_name], 10) = '" & GOVTIN(1) & "' and " & _
          "left(PHC027.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(2) & "' " & _
          "and PHC027.dbo.All_Providers.[prv_spec1] is not null and PHC027.dbo.All_Providers.[prv_spec1] <> '' and PHC027.dbo.All_Providers.[prv_spec1] <> ' '  "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = PHC027.dbo.All_Providers.[prv_spec1] " & _

'this one didnt work
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
'"where inbound_EDI_Providers.[85_SSN_TIN] = PHC027.dbo.All_Providers.PRV_TIN AND " & _
'"Left(inbound_EDI_Providers.[85_last_ORG],10) = left(PHC027.dbo.All_Providers.[PRV_fac/off_NAME], 10) and " & _
'"Left(inbound_EDI_Providers.[ZP4_Addr1],10) = left(PHC027.dbo.All_Providers.[Prv_Addr1], 10) and " & _
'"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
"Left(inbound_EDI_Providers.[85_last_ORG],10) = '" & GOVTIN(1) & "' and " & _
"Left(inbound_EDI_Providers.[ZP4_Addr1_FA],10) = '" & GOVTIN(2) & "' and " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
'          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_id] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20130815 - end Tin, office, Addr1_FA

'20130815 - NPI = NPI
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call PHCS_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
'mainQry = "select NPI from " & STRCLIENT_CODE & ".dbo.outbound_edi_providers "
mainQry = "select distinct NPI from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where spec_code is null or spec_code = ''"
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 PHC027.dbo.All_Providers.[prv_spec1], PHC027.dbo.All_Providers.[prv_eff_date] " & _
          "from PHC027.dbo.All_Providers " & _
          "where PHC027.dbo.All_Providers.prv_npi = '" & GOVTIN(0) & "' " & _
          "and PHC027.dbo.All_Providers.[prv_spec1] is not null and PHC027.dbo.All_Providers.[prv_spec1] <> '' and PHC027.dbo.All_Providers.[prv_spec1] <> ' '  "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[NPI] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20130815 - end NPI = NPI
End Function
Function External_PHCS027_Database_Specs_on_import_2()
'we changed this to outbound
'20130805 - lets keeps the same names that we use for GOV'T NPI
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

'20140429
Call Save_Original_Spec_027

'20130815 - BLI = bli id
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call PHCS_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct BLI_ID from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where spec_code is null or spec_code = ''"
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 PHC027.dbo.All_Providers.[prv_spec2], PHC027.dbo.All_Providers.[prv_eff_date] " & _
          "from PHC027.dbo.All_Providers " & _
          "where PHC027.dbo.All_Providers.prv_prov_id = '" & GOVTIN(0) & "' " & _
          "and PHC027.dbo.All_Providers.[prv_spec2] is not null and PHC027.dbo.All_Providers.[prv_spec2] <> '' and PHC027.dbo.All_Providers.[prv_spec2] <> ' '  "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_id] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20130815 - end BLI = bli id

'20130815 - Tin, first, last, Addr1
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call PHCS_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[82_lAST_ORG],5), " & _
          "left(inbound_EDI_Providers.[82_FIRST], 1), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where spec_code is null or spec_code = ''"
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 PHC027.dbo.All_Providers.[prv_spec2], PHC027.dbo.All_Providers.[prv_eff_date] " & _
          "from PHC027.dbo.All_Providers " & _
          "where PHC027.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(PHC027.dbo.All_Providers.[prv_last_name], 5) = '" & GOVTIN(1) & "' and " & _
          "left(PHC027.dbo.All_Providers.[prv_first_name], 1) = '" & GOVTIN(2) & "' and " & _
          "left(PHC027.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(3) & "' " & _
          "and PHC027.dbo.All_Providers.[prv_spec2] is not null and PHC027.dbo.All_Providers.[prv_spec2] <> '' and PHC027.dbo.All_Providers.[prv_spec2] <> ' '  "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = PHC027.dbo.All_Providers.[prv_spec2] " & _

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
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
Call PHCS_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[82_lAST_ORG],5), " & _
          "left(inbound_EDI_Providers.[82_FIRST], 1), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1_FA], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where spec_code is null or spec_code = ''"
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 PHC027.dbo.All_Providers.[prv_spec2], PHC027.dbo.All_Providers.[prv_eff_date] " & _
          "from PHC027.dbo.All_Providers " & _
          "where PHC027.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(PHC027.dbo.All_Providers.[prv_last_name], 5) = '" & GOVTIN(1) & "' and " & _
          "left(PHC027.dbo.All_Providers.[prv_first_name], 1) = '" & GOVTIN(2) & "' and " & _
          "left(PHC027.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(3) & "' " & _
          "and PHC027.dbo.All_Providers.[prv_spec2] is not null and PHC027.dbo.All_Providers.[prv_spec2] <> '' and PHC027.dbo.All_Providers.[prv_spec2] <> ' '  "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = PHC027.dbo.All_Providers.[prv_spec2] " & _

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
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

'20130815 - Tin, office, Addr1
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call PHCS_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[85_lAST_ORG],10), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where spec_code is null or spec_code = ''"
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars

mainQry = "select top 1 PHC027.dbo.All_Providers.[prv_spec2], PHC027.dbo.All_Providers.[prv_eff_date] " & _
          "from PHC027.dbo.All_Providers " & _
          "where PHC027.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(PHC027.dbo.All_Providers.[prv_fac/off_name], 10) = '" & GOVTIN(1) & "' and " & _
          "left(PHC027.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(2) & "' " & _
          "and PHC027.dbo.All_Providers.[prv_spec2] is not null and PHC027.dbo.All_Providers.[prv_spec2] <> '' and PHC027.dbo.All_Providers.[prv_spec2] <> ' '  "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = PHC027.dbo.All_Providers.[prv_spec2] " & _

'this one didnt work
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
'"where inbound_EDI_Providers.[85_SSN_TIN] = PHC027.dbo.All_Providers.PRV_TIN AND " & _
'"Left(inbound_EDI_Providers.[85_last_ORG],10) = left(PHC027.dbo.All_Providers.[PRV_fac/off_NAME], 10) and " & _
'"Left(inbound_EDI_Providers.[ZP4_Addr1],10) = left(PHC027.dbo.All_Providers.[Prv_Addr1], 10) and " & _
'"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
"Left(inbound_EDI_Providers.[85_last_ORG],10) = '" & GOVTIN(1) & "' and " & _
"Left(inbound_EDI_Providers.[ZP4_Addr1],10) = '" & GOVTIN(2) & "' and " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
'          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_id] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20130815 - Tin, office, Addr1

'20130815 - Tin, office, Addr1_FA
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call PHCS_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[85_lAST_ORG],10), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1_FA], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where spec_code is null or spec_code = ''"
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars

mainQry = "select top 1 PHC027.dbo.All_Providers.[prv_spec2], PHC027.dbo.All_Providers.[prv_eff_date] " & _
          "from PHC027.dbo.All_Providers " & _
          "where PHC027.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(PHC027.dbo.All_Providers.[prv_fac/off_name], 10) = '" & GOVTIN(1) & "' and " & _
          "left(PHC027.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(2) & "' " & _
          "and PHC027.dbo.All_Providers.[prv_spec2] is not null and PHC027.dbo.All_Providers.[prv_spec2] <> '' and PHC027.dbo.All_Providers.[prv_spec2] <> ' '  "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = PHC027.dbo.All_Providers.[prv_spec2] " & _

'this one didnt work
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
'"where inbound_EDI_Providers.[85_SSN_TIN] = PHC027.dbo.All_Providers.PRV_TIN AND " & _
'"Left(inbound_EDI_Providers.[85_last_ORG],10) = left(PHC027.dbo.All_Providers.[PRV_fac/off_NAME], 10) and " & _
'"Left(inbound_EDI_Providers.[ZP4_Addr1],10) = left(PHC027.dbo.All_Providers.[Prv_Addr1], 10) and " & _
'"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
"Left(inbound_EDI_Providers.[85_last_ORG],10) = '" & GOVTIN(1) & "' and " & _
"Left(inbound_EDI_Providers.[ZP4_Addr1_FA],10) = '" & GOVTIN(2) & "' and " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
'          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_id] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20130815 - end Tin, office, Addr1_FA

'20130815 - NPI = NPI
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call PHCS_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
'mainQry = "select NPI from " & STRCLIENT_CODE & ".dbo.outbound_edi_providers "
mainQry = "select distinct NPI from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where spec_code is null or spec_code = ''"
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 PHC027.dbo.All_Providers.[prv_spec2], PHC027.dbo.All_Providers.[prv_eff_date] " & _
          "from PHC027.dbo.All_Providers " & _
          "where PHC027.dbo.All_Providers.prv_npi = '" & GOVTIN(0) & "' " & _
          "and PHC027.dbo.All_Providers.[prv_spec2] is not null and PHC027.dbo.All_Providers.[prv_spec2] <> '' and PHC027.dbo.All_Providers.[prv_spec2] <> ' '  "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' , " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[effective_date] = '" & GOV_Values(1) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[NPI] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20130815 - end NPI = NPI
End Function
Function External_CAP165_Database_Specs_on_import()
'we changed this to outbound
'20130805 - lets keeps the same names that we use for GOV'T NPI
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = '' where FA_Country = 'MATCHED' "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20130815 - BLI_ID match
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Beech165_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
'20131018 - orig:
'mainQry = "select distinct BLI_ID from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where (spec_code is null or spec_code = '' or spec_code = ' ') and FA_Country = '' "
mainQry = "select distinct BLI_ID from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where FA_Country = '' "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 CAP165.dbo.All_Providers.[prv_spec1], CAP165.dbo.All_Providers.[prv_eff_date], CAP165.dbo.All_Providers.[prv_trm_date], CAP165.dbo.All_Providers.[PRV_NPI] " & _
          "from CAP165.dbo.All_Providers " & _
          "where CAP165.dbo.All_Providers.prv_prov_id = '" & GOVTIN(0) & "' " & _
          "and CAP165.dbo.All_Providers.[prv_spec1] is not null and CAP165.dbo.All_Providers.[prv_spec1] <> '' and CAP165.dbo.All_Providers.[prv_spec1] <> ' ' "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'20130906
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'CAP', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[bli_id] = '" & GOVTIN(0) & "' " & _
    "and a.FA_Country = '' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    '20130926 - copy NPI from table where inbound's is blank.
    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "NPI = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[bli_id] = '" & GOVTIN(0) & "' " & _
          "and (NPI is null or NPI = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "[82_NPI] = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[bli_id] = '" & GOVTIN(0) & "' " & _
          "and ([82_NPI] is null or [82_NPI] = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20130926 - end


    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = 'MATCHED' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[bli_id] = '" & GOVTIN(0) & "' " & _
          "and FA_Country = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130906 - end
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
'          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_id] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20130815 - end BLI_ID match

'20130815 - Tin, last, first, Addr
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Beech165_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[82_lAST_ORG],5), " & _
          "left(inbound_EDI_Providers.[82_FIRST], 1), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
          "where (spec_code is null or spec_code = '' or spec_code = ' ') " & _
          "and FA_Country = ''"
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
'20130906 - we want spec, eff, term.
'mainQry = "select top 1 CAP165.dbo.All_Providers.[prv_spec1] " & _

mainQry = "select top 1 CAP165.dbo.All_Providers.[prv_spec1], CAP165.dbo.All_Providers.[prv_eff_date], CAP165.dbo.All_Providers.[prv_trm_date], CAP165.dbo.All_Providers.[PRV_NPI] " & _
          "from CAP165.dbo.All_Providers " & _
          "where CAP165.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(CAP165.dbo.All_Providers.[prv_last_name], 5) = '" & GOVTIN(1) & "' and " & _
          "left(CAP165.dbo.All_Providers.[prv_first_name], 1) = '" & GOVTIN(2) & "' and " & _
          "left(CAP165.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(3) & "' " & _
          "and CAP165.dbo.All_Providers.[prv_spec1] is not null and CAP165.dbo.All_Providers.[prv_spec1] <> '' and CAP165.dbo.All_Providers.[prv_spec1] <> ' ' "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = CAP165.dbo.All_Providers.[prv_spec1] " & _

'20130906
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'CAP', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
    "Left(a.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
    "left(a.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
    "left(a.[ZP4_Addr1], 10) = '" & GOVTIN(3) & "' " & _
    "and a.FA_Country = '' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = 'MATCHED' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(3) & "' " & _
          "and FA_Country = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130906 - end

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
"where inbound_EDI_Providers.[85_SSN_TIN] = CAP165.dbo.All_Providers.PRV_TIN AND " & _
"Left(inbound_EDI_Providers.[82_lAST_ORG],5) = left(CAP165.dbo.All_Providers.PRV_LAST_NAME, 5) AND " & _
"left(inbound_EDI_Providers.[82_FIRST], 1) = left(CAP165.dbo.All_Providers.PRV_FIRST_NAME, 1) AND " & _
"left(inbound_EDI_Providers.[ZP4_Addr1], 10) = left(CAP165.dbo.All_Providers.PRV_Addr1, 10) AND " & _
"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If

GOVTIN.MoveNext
Wend
'20130815 - end Tin, last, first, Addr

'20130815 - Tin, first, last, FA_Addr
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Beech165_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[82_lAST_ORG],5), " & _
          "left(inbound_EDI_Providers.[82_FIRST], 1), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1_FA], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where (spec_code is null or spec_code = '' or spec_code = ' ') and FA_Country = '' "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 CAP165.dbo.All_Providers.[prv_spec1], CAP165.dbo.All_Providers.[prv_eff_date], CAP165.dbo.All_Providers.[prv_trm_date], CAP165.dbo.All_Providers.[PRV_NPI] " & _
          "from CAP165.dbo.All_Providers " & _
          "where CAP165.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(CAP165.dbo.All_Providers.[prv_last_name], 5) = '" & GOVTIN(1) & "' and " & _
          "left(CAP165.dbo.All_Providers.[prv_first_name], 1) = '" & GOVTIN(2) & "' and " & _
          "left(CAP165.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(3) & "' " & _
          "and CAP165.dbo.All_Providers.[prv_spec1] is not null and len(ltrim(rtrim(CAP165.dbo.All_Providers.[prv_spec1]))) > 0 "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'20130906
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'CAP', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
    "Left(a.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
    "left(a.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
    "left(a.[ZP4_Addr1_FA], 10) = '" & GOVTIN(3) & "' " & _
    "and a.FA_Country = '' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "

    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    '20130926 - copy NPI from table where inbound's is blank.
    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "NPI = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(3) & "' " & _
          "and (NPI is null or NPI = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "[82_NPI] = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(3) & "' " & _
          "and ([82_NPI] is null or [82_NPI] = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20130926 - end

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = 'MATCHED' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(3) & "' " & _
          "and FA_Country = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If

GOVTIN.MoveNext
Wend
'20130815 - end Tin, first, last, FA_Addr

'20130815 - end Tin, Office, Addr
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Beech165_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[85_lAST_ORG],10), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
          "where spec_code is null or spec_code = '' or spec_code = ' ' " & _
          "and FA_Country = '' "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars

mainQry = "select top 1 CAP165.dbo.All_Providers.[prv_spec1], CAP165.dbo.All_Providers.[prv_eff_date], CAP165.dbo.All_Providers.[prv_trm_date], CAP165.dbo.All_Providers.[PRV_NPI] " & _
          "from CAP165.dbo.All_Providers " & _
          "where CAP165.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(CAP165.dbo.All_Providers.[prv_fac/off_name], 10) = '" & GOVTIN(1) & "' and " & _
          "left(CAP165.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(2) & "' " & _
          "and CAP165.dbo.All_Providers.[prv_spec1] is not null and CAP165.dbo.All_Providers.[prv_spec1] <> '' and CAP165.dbo.All_Providers.[prv_spec1] <> ' ' "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = CAP165.dbo.All_Providers.[prv_spec1] " & _

'this one didnt work
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
'"where inbound_EDI_Providers.[85_SSN_TIN] = CAP165.dbo.All_Providers.PRV_TIN AND " & _
'"Left(inbound_EDI_Providers.[85_last_ORG],10) = left(CAP165.dbo.All_Providers.[PRV_fac/off_NAME], 10) and " & _
'"Left(inbound_EDI_Providers.[ZP4_Addr1],10) = left(CAP165.dbo.All_Providers.[Prv_Addr1], 10) and " & _
'"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "

'20130906
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'CAP', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
    "Left(a.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
    "left(a.[ZP4_Addr1], 10) = '" & GOVTIN(2) & "' " & _
    "and a.FA_Country = '' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    '20130926 - copy NPI from table where inbound's is blank.
    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "NPI = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(2) & "' " & _
          "and (NPI is null or NPI = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "[82_NPI] = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(2) & "' " & _
          "and ([82_NPI] is null or [82_NPI] = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20130926 - end

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = 'MATCHED' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(2) & "' " & _
          "and " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.FA_Country = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130906 - end

End If

GOVTIN.MoveNext
Wend
'20130815 - end Tin, Office, Addr

'20130815 - Tin, Office, Addr_FA
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Beech165_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[85_lAST_ORG],10), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1_FA], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
          "where spec_code is null or spec_code = '' or spec_code = ' ' " & _
          "and FA_Country = ''"

GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars

mainQry = "select top 1 CAP165.dbo.All_Providers.[prv_spec1], CAP165.dbo.All_Providers.[prv_eff_date], CAP165.dbo.All_Providers.[prv_trm_date], CAP165.dbo.All_Providers.[PRV_NPI] " & _
          "from CAP165.dbo.All_Providers " & _
          "where CAP165.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(CAP165.dbo.All_Providers.[prv_fac/off_name], 10) = '" & GOVTIN(1) & "' and " & _
          "left(CAP165.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(2) & "' " & _
          "and CAP165.dbo.All_Providers.[prv_spec1] is not null and CAP165.dbo.All_Providers.[prv_spec1] <> '' and CAP165.dbo.All_Providers.[prv_spec1] <> ' ' "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = CAP165.dbo.All_Providers.[prv_spec1] " & _

'this one didnt work
'mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
'"where inbound_EDI_Providers.[85_SSN_TIN] = CAP165.dbo.All_Providers.PRV_TIN AND " & _
'"Left(inbound_EDI_Providers.[85_last_ORG],10) = left(CAP165.dbo.All_Providers.[PRV_fac/off_NAME], 10) and " & _
'"Left(inbound_EDI_Providers.[ZP4_Addr1],10) = left(CAP165.dbo.All_Providers.[Prv_Addr1], 10) and " & _
'"(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "

mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'CAP', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
    "Left(a.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
    "left(a.[ZP4_Addr1_FA], 10) = '" & GOVTIN(2) & "' " & _
    "and a.FA_Country = '' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    '20130926 - copy NPI from table where inbound's is blank.
    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "NPI = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(2) & "' " & _
          "and (NPI is null or NPI = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "[82_NPI] = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(2) & "' " & _
          "and ([82_NPI] is null or [82_NPI] = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20130926 - end

     mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = 'MATCHED' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(2) & "' " & _
          "and " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.FA_Country = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
End If

GOVTIN.MoveNext
Wend
'this loops and gets the values from our external table again, is there a way to make it not do that?
'20130815 - end Tin, Office, Addr_FA

'''20130909 - commenting out the NPI match.  getting error:
'
'20130815 - NPI = NPI checking
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Beech165_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
'mainQry = "select NPI from " & STRCLIENT_CODE & ".dbo.outbound_edi_providers "
mainQry = "select distinct [NPI] from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
          "where (spec_code is null or spec_code = '' or spec_code = ' ') " & _
          "and FA_Country = ''"
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 CAP165.dbo.All_Providers.[prv_spec1], CAP165.dbo.All_Providers.[prv_eff_date], CAP165.dbo.All_Providers.[prv_trm_date]  " & _
          "from CAP165.dbo.All_Providers " & _
          "where CAP165.dbo.All_Providers.[prv_npi] = '" & GOVTIN(0) & "' " & _
          "and CAP165.dbo.All_Providers.[prv_spec1] is not null and CAP165.dbo.All_Providers.[prv_spec1] <> '' and CAP165.dbo.All_Providers.[prv_spec1] <> ' ' "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'CAP', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[NPI] = '" & GOVTIN(0) & "' " & _
    "and a.[FA_Country] = '' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

     mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = 'MATCHED' " & _
            "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[NPI] = '" & GOVTIN(0) & "' AND " & _
          "" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.FA_Country = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20130815 - end NPI = NPI checking
End Function


Function External_MUL165_Database_Specs_on_import()
'we changed this to outbound
'20130805 - lets keeps the same names that we use for GOV'T NPI
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = '' where FA_Country = 'MATCHED' "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20130815 - BLI = bli id
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Multiplan_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
'20131018 - orig
'mainQry = "select distinct BLI_ID from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where (spec_code is null or spec_code = '' or spec_code = ' ') and FA_Country = '' "
mainQry = "select distinct BLI_ID from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where FA_Country = '' "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 MUL027.dbo.All_Providers.[prv_spec1], MUL027.dbo.All_Providers.[prv_eff_date], MUL027.dbo.All_Providers.[prv_trm_date], MUL027.dbo.All_Providers.[PRV_NPI] " & _
          "from MUL027.dbo.All_Providers " & _
          "where MUL027.dbo.All_Providers.prv_prov_id = '" & GOVTIN(0) & "' " & _
          "and MUL027.dbo.All_Providers.[prv_spec1] is not null and MUL027.dbo.All_Providers.[prv_spec1] <> '' and MUL027.dbo.All_Providers.[prv_spec1] <> ' ' "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'MUL', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[bli_id] = '" & GOVTIN(0) & "' " & _
    "and a.FA_Country = '' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    '20130926 - copy NPI from table where inbound's is blank.
    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "NPI = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[bli_id] = '" & GOVTIN(0) & "' " & _
          "and (NPI is null or NPI = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "[82_NPI] = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[bli_id] = '" & GOVTIN(0) & "' " & _
          "and ([82_NPI] is null or [82_NPI] = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20130926 - end

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = 'MATCHED' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[bli_id] = '" & GOVTIN(0) & "' " & _
          "and FA_Country = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130906 - end

End If

GOVTIN.MoveNext
Wend
'20130815 - end BLI = bli id

'20130815 - Tin, first, last, Addr1
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Multiplan_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[82_lAST_ORG],5), " & _
          "left(inbound_EDI_Providers.[82_FIRST], 1), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
          "where (spec_code is null or spec_code = '' or spec_code = ' ') " & _
          "and FA_Country = ''"
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 MUL027.dbo.All_Providers.[prv_spec1], MUL027.dbo.All_Providers.[prv_eff_date], MUL027.dbo.All_Providers.[prv_trm_date], MUL027.dbo.All_Providers.[PRV_NPI] " & _
          "from MUL027.dbo.All_Providers " & _
          "where MUL027.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(MUL027.dbo.All_Providers.[prv_last_name], 5) = '" & GOVTIN(1) & "' and " & _
          "left(MUL027.dbo.All_Providers.[prv_first_name], 1) = '" & GOVTIN(2) & "' and " & _
          "left(MUL027.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(3) & "' " & _
          "and MUL027.dbo.All_Providers.[prv_spec1] is not null and MUL027.dbo.All_Providers.[prv_spec1] <> '' and MUL027.dbo.All_Providers.[prv_spec1] <> ' ' "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'20130906
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'MUL', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
    "Left(a.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
    "left(a.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
    "left(a.[ZP4_Addr1], 10) = '" & GOVTIN(3) & "' " & _
    "and a.FA_Country = '' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    '20130926 - copy NPI from table where inbound's is blank.
    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "NPI = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(3) & "' " & _
          "and (NPI is null or NPI = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "[82_NPI] = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(3) & "' " & _
          "and ([82_NPI] is null or [82_NPI] = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20130926 - end

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = 'MATCHED' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(3) & "' " & _
          "and FA_Country = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130906 - end

End If

GOVTIN.MoveNext
Wend
'20130815 - Tin, first, last, Addr1

'20130815 - Tin, last, first, Addr1_FA
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Multiplan_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[82_lAST_ORG],5), " & _
          "left(inbound_EDI_Providers.[82_FIRST], 1), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1_FA], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where (spec_code is null or spec_code = '' or spec_code = ' ') and FA_Country = '' "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 MUL027.dbo.All_Providers.[prv_spec1], MUL027.dbo.All_Providers.[prv_eff_date], MUL027.dbo.All_Providers.[prv_trm_date], MUL027.dbo.All_Providers.[PRV_NPI] " & _
          "from MUL027.dbo.All_Providers " & _
          "where MUL027.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(MUL027.dbo.All_Providers.[prv_last_name], 5) = '" & GOVTIN(1) & "' and " & _
          "left(MUL027.dbo.All_Providers.[prv_first_name], 1) = '" & GOVTIN(2) & "' and " & _
          "left(MUL027.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(3) & "' " & _
          "and MUL027.dbo.All_Providers.[prv_spec1] is not null and len(ltrim(rtrim(MUL027.dbo.All_Providers.[prv_spec1]))) > 0 "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'20130906
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'MUL', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
    "Left(a.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
    "left(a.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
    "left(a.[ZP4_Addr1_FA], 10) = '" & GOVTIN(3) & "' " & _
    "and a.FA_Country = '' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "

    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    '20130926 - copy NPI from table where inbound's is blank.
    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "NPI = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[bli_id] = '" & GOVTIN(0) & "' " & _
          "and (NPI is null or NPI = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "[82_NPI] = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[bli_id] = '" & GOVTIN(0) & "' " & _
          "and ([82_NPI] is null or [82_NPI] = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20130926 - end

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = 'MATCHED' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(3) & "' " & _
          "and FA_Country = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If

GOVTIN.MoveNext
Wend
'20130815 - end Tin, last, first, Addr1_FA

'20130815 - Tin, office, Addr1
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Multiplan_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[85_lAST_ORG],10), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
          "where spec_code is null or spec_code = '' or spec_code = ' ' " & _
          "and FA_Country = '' "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars

mainQry = "select top 1 MUL027.dbo.All_Providers.[prv_spec1], MUL027.dbo.All_Providers.[prv_eff_date], MUL027.dbo.All_Providers.[prv_trm_date], MUL027.dbo.All_Providers.[PRV_NPI] " & _
          "from MUL027.dbo.All_Providers " & _
          "where MUL027.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(MUL027.dbo.All_Providers.[prv_fac/off_name], 10) = '" & GOVTIN(1) & "' and " & _
          "left(MUL027.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(2) & "' " & _
          "and MUL027.dbo.All_Providers.[prv_spec1] is not null and MUL027.dbo.All_Providers.[prv_spec1] <> '' and MUL027.dbo.All_Providers.[prv_spec1] <> ' ' "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'20130906
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'MUL', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
    "Left(a.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
    "left(a.[ZP4_Addr1], 10) = '" & GOVTIN(2) & "' " & _
    "and a.FA_Country = '' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    '20130926 - copy NPI from table where inbound's is blank.
    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "NPI = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[bli_id] = '" & GOVTIN(0) & "' " & _
          "and (NPI is null or NPI = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "[82_NPI] = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[bli_id] = '" & GOVTIN(0) & "' " & _
          "and ([82_NPI] is null or [82_NPI] = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20130926 - end

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = 'MATCHED' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(2) & "' " & _
          "and " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.FA_Country = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130906 - end
End If

GOVTIN.MoveNext
Wend
'20130815 - Tin, office, Addr1

'20130815 - Tin, office, Addr1_FA
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Multiplan_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[85_lAST_ORG],10), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1_FA], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
          "where spec_code is null or spec_code = '' or spec_code = ' ' " & _
          "and FA_Country = ''"

GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars

mainQry = "select top 1 MUL027.dbo.All_Providers.[prv_spec1], MUL027.dbo.All_Providers.[prv_eff_date], MUL027.dbo.All_Providers.[prv_trm_date], MUL027.dbo.All_Providers.[PRV_NPI] " & _
          "from MUL027.dbo.All_Providers " & _
          "where MUL027.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(MUL027.dbo.All_Providers.[prv_fac/off_name], 10) = '" & GOVTIN(1) & "' and " & _
          "left(MUL027.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(2) & "' " & _
          "and MUL027.dbo.All_Providers.[prv_spec1] is not null and MUL027.dbo.All_Providers.[prv_spec1] <> '' and MUL027.dbo.All_Providers.[prv_spec1] <> ' ' "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'MUL', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
    "Left(a.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
    "left(a.[ZP4_Addr1_FA], 10) = '" & GOVTIN(2) & "' " & _
    "and a.FA_Country = '' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

         '20130926 - copy NPI from table where inbound's is blank.
    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "NPI = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(2) & "' " & _
          "and (NPI is null or NPI = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "[82_NPI] = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(2) & "' " & _
          "and ([82_NPI] is null or [82_NPI] = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20130926 - end

     mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = 'MATCHED' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(2) & "' " & _
          "and " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.FA_Country = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If

GOVTIN.MoveNext
Wend
'20130815 - end Tin, office, Addr1_FA

'20130815 - NPI = NPI
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Multiplan_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
'mainQry = "select NPI from " & STRCLIENT_CODE & ".dbo.outbound_edi_providers "
mainQry = "select distinct [NPI] from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
          "where (spec_code is null or spec_code = '' or spec_code = ' ') " & _
          "and FA_Country = ''"
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 MUL027.dbo.All_Providers.[prv_spec1], MUL027.dbo.All_Providers.[prv_eff_date], MUL027.dbo.All_Providers.[prv_trm_date] " & _
          "from MUL027.dbo.All_Providers " & _
          "where MUL027.dbo.All_Providers.prv_npi = '" & GOVTIN(0) & "' " & _
          "and MUL027.dbo.All_Providers.[prv_spec1] is not null and MUL027.dbo.All_Providers.[prv_spec1] <> '' and MUL027.dbo.All_Providers.[prv_spec1] <> ' ' "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'MUL', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[NPI] = '" & GOVTIN(0) & "' " & _
    "and a.[FA_Country] = '' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

     mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = 'MATCHED' " & _
            "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[NPI] = '" & GOVTIN(0) & "' AND " & _
          "" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.FA_Country = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20130815 - end NPI = NPI
End Function
Function External_PHCS165_Database_Specs_on_import()
'we changed this to outbound
'20130805 - lets keeps the same names that we use for GOV'T NPI
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = '' where FA_Country = 'MATCHED' "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20130815 - BLI = bli id
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call PHCS_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
'20131018
'mainQry = "select distinct BLI_ID from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where (spec_code is null or spec_code = '' or spec_code = ' ') and FA_Country = '' "
mainQry = "select distinct BLI_ID from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where  FA_Country = '' "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 PHC027.dbo.All_Providers.[prv_spec1], PHC027.dbo.All_Providers.[prv_eff_date], PHC027.dbo.All_Providers.[prv_trm_date], PHC027.dbo.All_Providers.[PRV_NPI] " & _
          "from PHC027.dbo.All_Providers " & _
          "where PHC027.dbo.All_Providers.prv_prov_id = '" & GOVTIN(0) & "' " & _
          "and PHC027.dbo.All_Providers.[prv_spec1] is not null and PHC027.dbo.All_Providers.[prv_spec1] <> '' and PHC027.dbo.All_Providers.[prv_spec1] <> ' ' "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'PHC', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[bli_id] = '" & GOVTIN(0) & "' " & _
    "and a.FA_Country = '' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    '20130926 - copy NPI from table where inbound's is blank.
    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "NPI = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[bli_id] = '" & GOVTIN(0) & "' " & _
          "and (NPI is null or NPI = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "[82_NPI] = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[bli_id] = '" & GOVTIN(0) & "' " & _
          "and ([82_NPI] is null or [82_NPI] = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20130926 - end

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = 'MATCHED' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[bli_id] = '" & GOVTIN(0) & "' " & _
          "and FA_Country = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130906 - end

End If

GOVTIN.MoveNext
Wend
'20130815 - end BLI = bli id

'20130815 - Tin, first, last, Addr1
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call PHCS_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[82_lAST_ORG],5), " & _
          "left(inbound_EDI_Providers.[82_FIRST], 1), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
          "where (spec_code is null or spec_code = '' or spec_code = ' ') " & _
          "and FA_Country = ''"
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 PHC027.dbo.All_Providers.[prv_spec1], PHC027.dbo.All_Providers.[prv_eff_date], PHC027.dbo.All_Providers.[prv_trm_date], PHC027.dbo.All_Providers.[PRV_NPI] " & _
          "from PHC027.dbo.All_Providers " & _
          "where PHC027.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(PHC027.dbo.All_Providers.[prv_last_name], 5) = '" & GOVTIN(1) & "' and " & _
          "left(PHC027.dbo.All_Providers.[prv_first_name], 1) = '" & GOVTIN(2) & "' and " & _
          "left(PHC027.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(3) & "' " & _
          "and PHC027.dbo.All_Providers.[prv_spec1] is not null and PHC027.dbo.All_Providers.[prv_spec1] <> '' and PHC027.dbo.All_Providers.[prv_spec1] <> ' ' "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'20130906
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'PHC', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
    "Left(a.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
    "left(a.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
    "left(a.[ZP4_Addr1], 10) = '" & GOVTIN(3) & "' " & _
    "and a.FA_Country = '' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

        '20130926 - copy NPI from table where inbound's is blank.
    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "NPI = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(3) & "' " & _
          "and (NPI is null or NPI = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "[82_NPI] = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(3) & "' " & _
          "and ([82_NPI] is null or [82_NPI] = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20130926 - end

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = 'MATCHED' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(3) & "' " & _
          "and FA_Country = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130906 - end

End If

GOVTIN.MoveNext
Wend
'20130815 - Tin, first, last, Addr1

'20130815 - Tin, last, first, Addr1_FA
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call PHCS_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[82_lAST_ORG],5), " & _
          "left(inbound_EDI_Providers.[82_FIRST], 1), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1_FA], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where (spec_code is null or spec_code = '' or spec_code = ' ') and FA_Country = '' "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 PHC027.dbo.All_Providers.[prv_spec1], PHC027.dbo.All_Providers.[prv_eff_date], PHC027.dbo.All_Providers.[prv_trm_date], PHC027.dbo.All_Providers.[PRV_NPI] " & _
          "from PHC027.dbo.All_Providers " & _
          "where PHC027.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(PHC027.dbo.All_Providers.[prv_last_name], 5) = '" & GOVTIN(1) & "' and " & _
          "left(PHC027.dbo.All_Providers.[prv_first_name], 1) = '" & GOVTIN(2) & "' and " & _
          "left(PHC027.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(3) & "' " & _
          "and PHC027.dbo.All_Providers.[prv_spec1] is not null and len(ltrim(rtrim(PHC027.dbo.All_Providers.[prv_spec1]))) > 0 "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'20130906
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'PHC', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
    "Left(a.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
    "left(a.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
    "left(a.[ZP4_Addr1_FA], 10) = '" & GOVTIN(3) & "' " & _
    "and a.FA_Country = '' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "

    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    '20130926 - copy NPI from table where inbound's is blank.
    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "NPI = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(3) & "' " & _
          "and (NPI is null or NPI = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "[82_NPI] = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(3) & "' " & _
          "and ([82_NPI] is null or [82_NPI] = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20130926 - end

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = 'MATCHED' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(3) & "' " & _
          "and FA_Country = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If

GOVTIN.MoveNext
Wend
'20130815 - end Tin, last, first, Addr1_FA

'20130815 - Tin, office, Addr1
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call PHCS_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[85_lAST_ORG],10), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
          "where spec_code is null or spec_code = '' or spec_code = ' ' " & _
          "and FA_Country = '' "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars

mainQry = "select top 1 PHC027.dbo.All_Providers.[prv_spec1], PHC027.dbo.All_Providers.[prv_eff_date], PHC027.dbo.All_Providers.[prv_trm_date], PHC027.dbo.All_Providers.[PRV_NPI] " & _
          "from PHC027.dbo.All_Providers " & _
          "where PHC027.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(PHC027.dbo.All_Providers.[prv_fac/off_name], 10) = '" & GOVTIN(1) & "' and " & _
          "left(PHC027.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(2) & "' " & _
          "and PHC027.dbo.All_Providers.[prv_spec1] is not null and PHC027.dbo.All_Providers.[prv_spec1] <> '' and PHC027.dbo.All_Providers.[prv_spec1] <> ' ' "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'20130906
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'PHC', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
    "Left(a.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
    "left(a.[ZP4_Addr1], 10) = '" & GOVTIN(2) & "' " & _
    "and a.FA_Country = '' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "[82_NPI] = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(2) & "' " & _
          "and ([82_NPI] is null or [82_NPI] = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20130926 - end

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = 'MATCHED' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(2) & "' " & _
          "and FA_Country = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130906 - end

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = 'MATCHED' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(2) & "' " & _
          "and " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.FA_Country = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130906 - end
End If

GOVTIN.MoveNext
Wend
'20130815 - Tin, office, Addr1

'20130815 - Tin, office, Addr1_FA
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call PHCS_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[85_lAST_ORG],10), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1_FA], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
          "where spec_code is null or spec_code = '' or spec_code = ' ' " & _
          "and FA_Country = ''"

GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars

mainQry = "select top 1 PHC027.dbo.All_Providers.[prv_spec1], PHC027.dbo.All_Providers.[prv_eff_date], PHC027.dbo.All_Providers.[prv_trm_date], PHC027.dbo.All_Providers.[PRV_NPI] " & _
          "from PHC027.dbo.All_Providers " & _
          "where PHC027.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(PHC027.dbo.All_Providers.[prv_fac/off_name], 10) = '" & GOVTIN(1) & "' and " & _
          "left(PHC027.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(2) & "' " & _
          "and PHC027.dbo.All_Providers.[prv_spec1] is not null and PHC027.dbo.All_Providers.[prv_spec1] <> '' and PHC027.dbo.All_Providers.[prv_spec1] <> ' ' "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'PHC', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
    "Left(a.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
    "left(a.[ZP4_Addr1_FA], 10) = '" & GOVTIN(2) & "' " & _
    "and a.FA_Country = '' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    '20130926 - copy NPI from table where inbound's is blank.
    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "NPI = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(2) & "' " & _
          "and (NPI is null or NPI = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "[82_NPI] = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(2) & "' " & _
          "and ([82_NPI] is null or [82_NPI] = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20130926 - end

     mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = 'MATCHED' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(2) & "' " & _
          "and " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.FA_Country = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If

GOVTIN.MoveNext
Wend
'20130815 - end Tin, office, Addr1_FA

'20130815 - NPI = NPI
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call PHCS_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
'mainQry = "select NPI from " & STRCLIENT_CODE & ".dbo.outbound_edi_providers "
mainQry = "select distinct [NPI] from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
          "where (spec_code is null or spec_code = '' or spec_code = ' ') " & _
          "and FA_Country = ''"
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 PHC027.dbo.All_Providers.[prv_spec1], PHC027.dbo.All_Providers.[prv_eff_date], PHC027.dbo.All_Providers.[prv_trm_date] " & _
          "from PHC027.dbo.All_Providers " & _
          "where PHC027.dbo.All_Providers.prv_npi = '" & GOVTIN(0) & "' " & _
          "and PHC027.dbo.All_Providers.[prv_spec1] is not null and PHC027.dbo.All_Providers.[prv_spec1] <> '' and PHC027.dbo.All_Providers.[prv_spec1] <> ' ' "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'PHC', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[NPI] = '" & GOVTIN(0) & "' " & _
    "and a.[FA_Country] = '' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

     mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = 'MATCHED' " & _
            "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[NPI] = '" & GOVTIN(0) & "' AND " & _
          "" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.FA_Country = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20130815 - end NPI = NPI
End Function
Function External_IDP165_Database_Specs_on_import()
'we changed this to outbound
'20130805 - lets keeps the same names that we use for GOV'T NPI
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = '' where FA_Country = 'MATCHED' "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20130815 - BLI = bli id
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call IDP_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
'20131018 - orig:
'mainQry = "select distinct BLI_ID from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where (spec_code is null or spec_code = '' or spec_code = ' ') and FA_Country = '' "
mainQry = "select distinct BLI_ID from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where FA_Country = '' "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 IDP.dbo.All_Providers.[prv_spec1], IDP.dbo.All_Providers.[prv_eff_date], IDP.dbo.All_Providers.[prv_trm_date], IDP.dbo.All_Providers.[PRV_NPI] " & _
          "from IDP.dbo.All_Providers " & _
          "where IDP.dbo.All_Providers.prv_prov_id = '" & GOVTIN(0) & "' " & _
          "and IDP.dbo.All_Providers.[prv_spec1] is not null and IDP.dbo.All_Providers.[prv_spec1] <> '' and IDP.dbo.All_Providers.[prv_spec1] <> ' ' "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'IDP', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[bli_id] = '" & GOVTIN(0) & "' " & _
    "and a.FA_Country = '' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    '20130926 - copy NPI from table where inbound's is blank.
    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "NPI = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[bli_id] = '" & GOVTIN(0) & "' " & _
          "and (NPI is null or NPI = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "[82_NPI] = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[bli_id] = '" & GOVTIN(0) & "' " & _
          "and ([82_NPI] is null or [82_NPI] = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20130926 - end

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = 'MATCHED' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[bli_id] = '" & GOVTIN(0) & "' " & _
          "and FA_Country = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130906 - end

End If

GOVTIN.MoveNext
Wend
'20130815 - end BLI = bli id

'20130815 - Tin, first, last, Addr1
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call IDP_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[82_lAST_ORG],5), " & _
          "left(inbound_EDI_Providers.[82_FIRST], 1), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
          "where (spec_code is null or spec_code = '' or spec_code = ' ') " & _
          "and FA_Country = ''"
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 IDP.dbo.All_Providers.[prv_spec1], IDP.dbo.All_Providers.[prv_eff_date], IDP.dbo.All_Providers.[prv_trm_date], IDP.dbo.All_Providers.[PRV_NPI] " & _
          "from IDP.dbo.All_Providers " & _
          "where IDP.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(IDP.dbo.All_Providers.[prv_last_name], 5) = '" & GOVTIN(1) & "' and " & _
          "left(IDP.dbo.All_Providers.[prv_first_name], 1) = '" & GOVTIN(2) & "' and " & _
          "left(IDP.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(3) & "' " & _
          "and IDP.dbo.All_Providers.[prv_spec1] is not null and IDP.dbo.All_Providers.[prv_spec1] <> '' and IDP.dbo.All_Providers.[prv_spec1] <> ' ' "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'20130906
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'IDP', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
    "Left(a.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
    "left(a.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
    "left(a.[ZP4_Addr1], 10) = '" & GOVTIN(3) & "' " & _
    "and a.FA_Country = '' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    '20130926 - copy NPI from table where inbound's is blank.
    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "NPI = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(3) & "' " & _
          "and (NPI is null or NPI = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "[82_NPI] = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(3) & "' " & _
          "and ([82_NPI] is null or [82_NPI] = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20130926 - end

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = 'MATCHED' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(3) & "' " & _
          "and FA_Country = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130906 - end

End If

GOVTIN.MoveNext
Wend
'20130815 - Tin, first, last, Addr1

'20130815 - Tin, last, first, Addr1_FA
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call IDP_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[82_lAST_ORG],5), " & _
          "left(inbound_EDI_Providers.[82_FIRST], 1), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1_FA], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where (spec_code is null or spec_code = '' or spec_code = ' ') and FA_Country = '' "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 IDP.dbo.All_Providers.[prv_spec1], IDP.dbo.All_Providers.[prv_eff_date], IDP.dbo.All_Providers.[prv_trm_date], IDP.dbo.All_Providers.[PRV_NPI] " & _
          "from IDP.dbo.All_Providers " & _
          "where IDP.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(IDP.dbo.All_Providers.[prv_last_name], 5) = '" & GOVTIN(1) & "' and " & _
          "left(IDP.dbo.All_Providers.[prv_first_name], 1) = '" & GOVTIN(2) & "' and " & _
          "left(IDP.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(3) & "' " & _
          "and IDP.dbo.All_Providers.[prv_spec1] is not null and len(ltrim(rtrim(IDP.dbo.All_Providers.[prv_spec1]))) > 0 "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'20130906
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'IDP', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
    "Left(a.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
    "left(a.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
    "left(a.[ZP4_Addr1_FA], 10) = '" & GOVTIN(3) & "' " & _
    "and a.FA_Country = '' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "

    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    '20130926 - copy NPI from table where inbound's is blank.
    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "NPI = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(3) & "' " & _
          "and (NPI is null or NPI = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "[82_NPI] = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(3) & "' " & _
          "and ([82_NPI] is null or [82_NPI] = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20130926 - end

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = 'MATCHED' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(3) & "' " & _
          "and FA_Country = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If

GOVTIN.MoveNext
Wend
'20130815 - end Tin, last, first, Addr1_FA

'20130815 - Tin, office, Addr1
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call IDP_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[85_lAST_ORG],10), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
          "where spec_code is null or spec_code = '' or spec_code = ' ' " & _
          "and FA_Country = '' "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars

mainQry = "select top 1 IDP.dbo.All_Providers.[prv_spec1], IDP.dbo.All_Providers.[prv_eff_date], IDP.dbo.All_Providers.[prv_trm_date], IDP.dbo.All_Providers.[PRV_NPI] " & _
          "from IDP.dbo.All_Providers " & _
          "where IDP.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(IDP.dbo.All_Providers.[prv_fac/off_name], 10) = '" & GOVTIN(1) & "' and " & _
          "left(IDP.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(2) & "' " & _
          "and IDP.dbo.All_Providers.[prv_spec1] is not null and IDP.dbo.All_Providers.[prv_spec1] <> '' and IDP.dbo.All_Providers.[prv_spec1] <> ' ' "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'20130906
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'IDP', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
    "Left(a.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
    "left(a.[ZP4_Addr1], 10) = '" & GOVTIN(2) & "' " & _
    "and a.FA_Country = '' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    '20130926 - copy NPI from table where inbound's is blank.
    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "NPI = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(2) & "' " & _
          "and (NPI is null or NPI = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "[82_NPI] = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(2) & "' " & _
          "and ([82_NPI] is null or [82_NPI] = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20130926 - end

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = 'MATCHED' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(2) & "' " & _
          "and " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.FA_Country = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130906 - end
End If

GOVTIN.MoveNext
Wend
'20130815 - Tin, office, Addr1

'20130815 - Tin, office, Addr1_FA
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call IDP_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[85_lAST_ORG],10), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1_FA], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
          "where spec_code is null or spec_code = '' or spec_code = ' ' " & _
          "and FA_Country = ''"

GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars

mainQry = "select top 1 IDP.dbo.All_Providers.[prv_spec1], IDP.dbo.All_Providers.[prv_eff_date], IDP.dbo.All_Providers.[prv_trm_date], IDP.dbo.All_Providers.[PRV_NPI] " & _
          "from IDP.dbo.All_Providers " & _
          "where IDP.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(IDP.dbo.All_Providers.[prv_fac/off_name], 10) = '" & GOVTIN(1) & "' and " & _
          "left(IDP.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(2) & "' " & _
          "and IDP.dbo.All_Providers.[prv_spec1] is not null and IDP.dbo.All_Providers.[prv_spec1] <> '' and IDP.dbo.All_Providers.[prv_spec1] <> ' ' "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'IDP', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
    "Left(a.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
    "left(a.[ZP4_Addr1_FA], 10) = '" & GOVTIN(2) & "' " & _
    "and a.FA_Country = '' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    '20130926 - copy NPI from table where inbound's is blank.
    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "NPI = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(2) & "' " & _
          "and (NPI is null or NPI = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "[82_NPI] = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(2) & "' " & _
          "and ([82_NPI] is null or [82_NPI] = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20130926 - end

     mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = 'MATCHED' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(2) & "' " & _
          "and " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.FA_Country = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If

GOVTIN.MoveNext
Wend
'20130815 - end Tin, office, Addr1_FA

'20130815 - NPI = NPI
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call IDP_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
'mainQry = "select NPI from " & STRCLIENT_CODE & ".dbo.outbound_edi_providers "
mainQry = "select distinct [NPI] from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
          "where (spec_code is null or spec_code = '' or spec_code = ' ') " & _
          "and FA_Country = ''"
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 IDP.dbo.All_Providers.[prv_spec1], IDP.dbo.All_Providers.[prv_eff_date], IDP.dbo.All_Providers.[prv_trm_date] " & _
          "from IDP.dbo.All_Providers " & _
          "where IDP.dbo.All_Providers.prv_npi = '" & GOVTIN(0) & "' " & _
          "and IDP.dbo.All_Providers.[prv_spec1] is not null and IDP.dbo.All_Providers.[prv_spec1] <> '' and IDP.dbo.All_Providers.[prv_spec1] <> ' ' "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'IDP', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[NPI] = '" & GOVTIN(0) & "' " & _
    "and a.[FA_Country] = '' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)


     mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = 'MATCHED' " & _
            "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[NPI] = '" & GOVTIN(0) & "' AND " & _
          "" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.FA_Country = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20130815 - end NPI = NPI
End Function
Function External_CONN165_Database_Specs_on_import()
'we changed this to outbound
'20130805 - lets keeps the same names that we use for GOV'T NPI
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = '' where FA_Country = 'MATCHED' "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20130815 - BLI = bli id
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Conn_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
'20131018
'mainQry = "select distinct BLI_ID from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where (spec_code is null or spec_code = '' or spec_code = ' ') and FA_Country = '' "
mainQry = "select distinct BLI_ID from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where FA_Country = '' "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

'20130930 - need to add prv_fee_Sched - GOV_Values(4)
While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 Conn.dbo.All_Providers.[prv_spec1], Conn.dbo.All_Providers.[prv_eff_date], Conn.dbo.All_Providers.[prv_trm_date], Conn.dbo.All_Providers.[PRV_NPI], Conn.dbo.All_Providers.[PRV_fee_sched] " & _
          "from Conn.dbo.All_Providers " & _
          "where Conn.dbo.All_Providers.prv_prov_id = '" & GOVTIN(0) & "' " & _
          "and Conn.dbo.All_Providers.[prv_spec1] is not null and Conn.dbo.All_Providers.[prv_spec1] <> '' and Conn.dbo.All_Providers.[prv_spec1] <> ' ' "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'20131018 - orig
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'CONN', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, '" & GOV_Values(4) & "', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[bli_id] = '" & GOVTIN(0) & "' " & _
    "and a.FA_Country = '' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

'mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'CONN', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, '" & GOV_Values(4) & "', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[bli_id] = '" & GOVTIN(0) & "' " & _
    "and a.FA_Country = '' " & _
    "and (a.spec_code is null or a.spec_code = '') " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
    'x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20131018 - where we do have a spec from the claim
'mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.Spec_Code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'CONN', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, '" & GOV_Values(4) & "', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[bli_id] = '" & GOVTIN(0) & "' " & _
    "and a.FA_Country = '' " & _
    "and (a.spec_code is not null and a.spec_code <> '') " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
    'x = ExecuteSQL2(mainQry, spErr, sqlRow)



    '20130926 - copy NPI from table where inbound's is blank.
    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "NPI = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[bli_id] = '" & GOVTIN(0) & "' " & _
          "and (NPI is null or NPI = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "[82_NPI] = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[bli_id] = '" & GOVTIN(0) & "' " & _
          "and ([82_NPI] is null or [82_NPI] = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20130926 - end

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = 'MATCHED' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[bli_id] = '" & GOVTIN(0) & "' " & _
          "and FA_Country = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130906 - end

End If

GOVTIN.MoveNext
Wend
'20130815 - end BLI = bli id

'20130815 - Tin, first, last, Addr1
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Conn_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
'20131018
'mainQry = "select [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[82_lAST_ORG],5), " & _
          "left(inbound_EDI_Providers.[82_FIRST], 1), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
          "where (spec_code is null or spec_code = '' or spec_code = ' ') " & _
          "and FA_Country = ''"
mainQry = "select [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[82_lAST_ORG],5), " & _
          "left(inbound_EDI_Providers.[82_FIRST], 1), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
          "where " & _
          " FA_Country = ''"
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 Conn.dbo.All_Providers.[prv_spec1], Conn.dbo.All_Providers.[prv_eff_date], Conn.dbo.All_Providers.[prv_trm_date], Conn.dbo.All_Providers.[PRV_NPI], Conn.dbo.All_Providers.[PRV_fee_sched] " & _
          "from Conn.dbo.All_Providers " & _
          "where Conn.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(Conn.dbo.All_Providers.[prv_last_name], 5) = '" & GOVTIN(1) & "' and " & _
          "left(Conn.dbo.All_Providers.[prv_first_name], 1) = '" & GOVTIN(2) & "' and " & _
          "left(Conn.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(3) & "' " & _
          "and Conn.dbo.All_Providers.[prv_spec1] is not null and Conn.dbo.All_Providers.[prv_spec1] <> '' and Conn.dbo.All_Providers.[prv_spec1] <> ' ' "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'20130906
'20131018 - orig:
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'CONN', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, '" & GOV_Values(4) & "', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
    "Left(a.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
    "left(a.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
    "left(a.[ZP4_Addr1], 10) = '" & GOVTIN(3) & "' " & _
    "and a.FA_Country = '' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'CONN', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, '" & GOV_Values(4) & "', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
    "Left(a.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
    "left(a.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
    "left(a.[ZP4_Addr1], 10) = '" & GOVTIN(3) & "' " & _
    "and a.FA_Country = '' " & _
    "and (a.spec_code is null or a.spec_code = '') " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)

'mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'CONN', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, '" & GOV_Values(4) & "', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
    "Left(a.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
    "left(a.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
    "left(a.[ZP4_Addr1], 10) = '" & GOVTIN(3) & "' " & _
    "and a.FA_Country = '' " & _
    "and (a.spec_code is not null and a.spec_code <> '') " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    '20130926 - copy NPI from table where inbound's is blank.
    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "NPI = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(3) & "' " & _
          "and (NPI is null or NPI = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "[82_NPI] = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(3) & "' " & _
          "and ([82_NPI] is null or [82_NPI] = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20130926 - end

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = 'MATCHED' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(3) & "' " & _
          "and FA_Country = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130906 - end

End If

GOVTIN.MoveNext
Wend
'20130815 - Tin, first, last, Addr1

'20130815 - Tin, last, first, Addr1_FA
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Conn_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
'20131018
'mainQry = "select [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[82_lAST_ORG],5), " & _
          "left(inbound_EDI_Providers.[82_FIRST], 1), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1_FA], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where (spec_code is null or spec_code = '' or spec_code = ' ') and FA_Country = '' "
mainQry = "select [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[82_lAST_ORG],5), " & _
          "left(inbound_EDI_Providers.[82_FIRST], 1), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1_FA], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where FA_Country = '' "

GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 Conn.dbo.All_Providers.[prv_spec1], Conn.dbo.All_Providers.[prv_eff_date], Conn.dbo.All_Providers.[prv_trm_date], Conn.dbo.All_Providers.[PRV_NPI], Conn.dbo.All_Providers.[PRV_fee_sched] " & _
          "from Conn.dbo.All_Providers " & _
          "where Conn.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(Conn.dbo.All_Providers.[prv_last_name], 5) = '" & GOVTIN(1) & "' and " & _
          "left(Conn.dbo.All_Providers.[prv_first_name], 1) = '" & GOVTIN(2) & "' and " & _
          "left(Conn.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(3) & "' " & _
          "and Conn.dbo.All_Providers.[prv_spec1] is not null and len(ltrim(rtrim(Conn.dbo.All_Providers.[prv_spec1]))) > 0 "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'20130906
'20131018 - orig:
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'CONN', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, '" & GOV_Values(4) & "', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
    "Left(a.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
    "left(a.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
    "left(a.[ZP4_Addr1_FA], 10) = '" & GOVTIN(3) & "' " & _
    "and a.FA_Country = '' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

'mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'CONN', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, '" & GOV_Values(4) & "', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
    "Left(a.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
    "left(a.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
    "left(a.[ZP4_Addr1_FA], 10) = '" & GOVTIN(3) & "' " & _
    "and a.FA_Country = '' " & _
    "and (a.spec_code is null or a.spec_code = '') " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)

'mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'CONN', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, '" & GOV_Values(4) & "', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
    "Left(a.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
    "left(a.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
    "left(a.[ZP4_Addr1_FA], 10) = '" & GOVTIN(3) & "' " & _
    "and a.FA_Country = '' " & _
    "and (a.spec_code is not null and a.spec_code <> '') " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    '20130926 - copy NPI from table where inbound's is blank.
    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "NPI = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[bli_id] = '" & GOVTIN(0) & "' " & _
          "and (NPI is null or NPI = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "[82_NPI] = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[bli_id] = '" & GOVTIN(0) & "' " & _
          "and ([82_NPI] is null or [82_NPI] = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20130926 - end

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = 'MATCHED' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(3) & "' " & _
          "and FA_Country = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If

GOVTIN.MoveNext
Wend
'20130815 - end Tin, last, first, Addr1_FA

'20130815 - Tin, office, Addr1
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Conn_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
'20131018
'mainQry = "select distinct [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[85_lAST_ORG],10), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
          "where spec_code is null or spec_code = '' or spec_code = ' ' " & _
          "and FA_Country = '' "
mainQry = "select distinct [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[85_lAST_ORG],10), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
          "where " & _
          " FA_Country = '' "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars

mainQry = "select top 1 Conn.dbo.All_Providers.[prv_spec1], Conn.dbo.All_Providers.[prv_eff_date], Conn.dbo.All_Providers.[prv_trm_date], Conn.dbo.All_Providers.[PRV_NPI], Conn.dbo.All_Providers.[PRV_fee_sched] " & _
          "from Conn.dbo.All_Providers " & _
          "where Conn.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(Conn.dbo.All_Providers.[prv_fac/off_name], 10) = '" & GOVTIN(1) & "' and " & _
          "left(Conn.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(2) & "' " & _
          "and Conn.dbo.All_Providers.[prv_spec1] is not null and Conn.dbo.All_Providers.[prv_spec1] <> '' and Conn.dbo.All_Providers.[prv_spec1] <> ' ' "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'20130906
'20131018 - orig
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'CONN', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, '" & GOV_Values(4) & "', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
    "Left(a.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
    "left(a.[ZP4_Addr1], 10) = '" & GOVTIN(2) & "' " & _
    "and a.FA_Country = '' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

'mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'CONN', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, '" & GOV_Values(4) & "', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
    "Left(a.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
    "left(a.[ZP4_Addr1], 10) = '" & GOVTIN(2) & "' " & _
    "and a.FA_Country = '' " & _
    "and (a.spec_code is null or a.spec_code = '') " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)

'mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'CONN', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, '" & GOV_Values(4) & "', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
    "Left(a.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
    "left(a.[ZP4_Addr1], 10) = '" & GOVTIN(2) & "' " & _
    "and a.FA_Country = '' " & _
    "and (a.spec_code is not null and a.spec_code <> '') " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    '20130926 - copy NPI from table where inbound's is blank.
    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "NPI = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(2) & "' " & _
          "and (NPI is null or NPI = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "[82_NPI] = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(2) & "' " & _
          "and ([82_NPI] is null or [82_NPI] = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20130926 - end

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = 'MATCHED' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(2) & "' " & _
          "and " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.FA_Country = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130906 - end
End If

GOVTIN.MoveNext
Wend
'20130815 - Tin, office, Addr1

'20130815 - Tin, office, Addr1_FA
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Conn_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
'20131018
'mainQry = "select distinct [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[85_lAST_ORG],10), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1_FA], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
          "where spec_code is null or spec_code = '' or spec_code = ' ' " & _
          "and FA_Country = ''"
mainQry = "select distinct [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[85_lAST_ORG],10), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1_FA], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
          "where " & _
          " FA_Country = ''"

GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars

mainQry = "select top 1 Conn.dbo.All_Providers.[prv_spec1], Conn.dbo.All_Providers.[prv_eff_date], Conn.dbo.All_Providers.[prv_trm_date], Conn.dbo.All_Providers.[PRV_NPI], Conn.dbo.All_Providers.[PRV_fee_sched] " & _
          "from Conn.dbo.All_Providers " & _
          "where Conn.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(Conn.dbo.All_Providers.[prv_fac/off_name], 10) = '" & GOVTIN(1) & "' and " & _
          "left(Conn.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(2) & "' " & _
          "and Conn.dbo.All_Providers.[prv_spec1] is not null and Conn.dbo.All_Providers.[prv_spec1] <> '' and Conn.dbo.All_Providers.[prv_spec1] <> ' ' "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'20131018 - orig
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'CONN', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, '" & GOV_Values(4) & "', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
    "Left(a.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
    "left(a.[ZP4_Addr1_FA], 10) = '" & GOVTIN(2) & "' " & _
    "and a.FA_Country = '' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

'mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'CONN', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, '" & GOV_Values(4) & "', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
    "Left(a.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
    "left(a.[ZP4_Addr1_FA], 10) = '" & GOVTIN(2) & "' " & _
    "and a.FA_Country = '' " & _
    "and (a.spec_code is null or a.spec_code = '') " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)

'mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'CONN', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, '" & GOV_Values(4) & "', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
    "Left(a.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
    "left(a.[ZP4_Addr1_FA], 10) = '" & GOVTIN(2) & "' " & _
    "and a.FA_Country = '' " & _
    "and (a.spec_code is not null and a.spec_code <> '') " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    '20130926 - copy NPI from table where inbound's is blank.
    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.NPI = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(2) & "' " & _
          "and (" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.NPI is null or NPI = '') and " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.FA_Country = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "[82_NPI] = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(2) & "' " & _
          "and ([82_NPI] is null or [82_NPI] = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20130926 - end

     mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = 'MATCHED' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(2) & "' " & _
          "and " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.FA_Country = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If

GOVTIN.MoveNext
Wend
'20130815 - end Tin, office, Addr1_FA

'20130815 - NPI = NPI
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call Conn_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
'mainQry = "select NPI from " & STRCLIENT_CODE & ".dbo.outbound_edi_providers "
'20131018
'mainQry = "select distinct [NPI] from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
          "where (spec_code is null or spec_code = '' or spec_code = ' ') " & _
          "and FA_Country = ''"
mainQry = "select distinct [NPI] from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
          "where " & _
          " FA_Country = ''"
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 Conn.dbo.All_Providers.[prv_spec1], Conn.dbo.All_Providers.[prv_eff_date], Conn.dbo.All_Providers.[prv_trm_date], Conn.dbo.All_Providers.[PRV_NPI], Conn.dbo.All_Providers.[PRV_fee_sched] " & _
          "from Conn.dbo.All_Providers " & _
          "where Conn.dbo.All_Providers.prv_npi = '" & GOVTIN(0) & "' " & _
          "and Conn.dbo.All_Providers.[prv_spec1] is not null and Conn.dbo.All_Providers.[prv_spec1] <> '' and Conn.dbo.All_Providers.[prv_spec1] <> ' ' "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'20131018 - orig
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'CONN', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, '" & GOV_Values(4) & "', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[NPI] = '" & GOVTIN(0) & "' " & _
    "and a.[FA_Country] = '' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

'mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'CONN', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, '" & GOV_Values(4) & "', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[NPI] = '" & GOVTIN(0) & "' " & _
    "and a.[FA_Country] = '' " & _
    "and (a.spec_code is null or a.spec_code = '') " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)

'mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, a.spec_code, a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'CONN', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, '" & GOV_Values(4) & "', a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[NPI] = '" & GOVTIN(0) & "' " & _
    "and a.[FA_Country] = '' " & _
    "and (a.spec_code is not null and a.spec_code <> '') " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
'    x = ExecuteSQL2(mainQry, spErr, sqlRow)


     mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = 'MATCHED' " & _
            "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[NPI] = '" & GOVTIN(0) & "' AND " & _
          "" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.FA_Country = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20130815 - end NPI = NPI
End Function
Function External_HIN165_Database_Specs_on_import()
'we changed this to outbound
'20130805 - lets keeps the same names that we use for GOV'T NPI
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = '' where FA_Country = 'MATCHED' "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20130815 - BLI = bli id
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call HIN_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
'20131018
'mainQry = "select distinct BLI_ID from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where (spec_code is null or spec_code = '' or spec_code = ' ') and FA_Country = '' "
mainQry = "select distinct BLI_ID from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where FA_Country = '' "

GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 HIN.dbo.All_Providers.[prv_spec1], HIN.dbo.All_Providers.[prv_eff_date], HIN.dbo.All_Providers.[prv_trm_date], HIN.dbo.All_Providers.[PRV_NPI] " & _
          "from HIN.dbo.All_Providers " & _
          "where HIN.dbo.All_Providers.prv_prov_id = '" & GOVTIN(0) & "' " & _
          "and HIN.dbo.All_Providers.[prv_spec1] is not null and HIN.dbo.All_Providers.[prv_spec1] <> '' and HIN.dbo.All_Providers.[prv_spec1] <> ' ' "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'HIN', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[bli_id] = '" & GOVTIN(0) & "' " & _
    "and a.FA_Country = '' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    '20130926 - copy NPI from table where inbound's is blank.
    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "NPI = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[bli_id] = '" & GOVTIN(0) & "' " & _
          "and (NPI is null or NPI = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "[82_NPI] = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[bli_id] = '" & GOVTIN(0) & "' " & _
          "and ([82_NPI] is null or [82_NPI] = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20130926 - end

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = 'MATCHED' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[bli_id] = '" & GOVTIN(0) & "' " & _
          "and FA_Country = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130906 - end

End If

GOVTIN.MoveNext
Wend
'20130815 - end BLI = bli id

'20130815 - Tin, first, last, Addr1
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call HIN_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[82_lAST_ORG],5), " & _
          "left(inbound_EDI_Providers.[82_FIRST], 1), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
          "where (spec_code is null or spec_code = '' or spec_code = ' ') " & _
          "and FA_Country = ''"
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 HIN.dbo.All_Providers.[prv_spec1], HIN.dbo.All_Providers.[prv_eff_date], HIN.dbo.All_Providers.[prv_trm_date], HIN.dbo.All_Providers.[PRV_NPI] " & _
          "from HIN.dbo.All_Providers " & _
          "where HIN.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(HIN.dbo.All_Providers.[prv_last_name], 5) = '" & GOVTIN(1) & "' and " & _
          "left(HIN.dbo.All_Providers.[prv_first_name], 1) = '" & GOVTIN(2) & "' and " & _
          "left(HIN.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(3) & "' " & _
          "and HIN.dbo.All_Providers.[prv_spec1] is not null and HIN.dbo.All_Providers.[prv_spec1] <> '' and HIN.dbo.All_Providers.[prv_spec1] <> ' ' "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'20130906
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'HIN', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
    "Left(a.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
    "left(a.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
    "left(a.[ZP4_Addr1], 10) = '" & GOVTIN(3) & "' " & _
    "and a.FA_Country = '' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    '20130926 - copy NPI from table where inbound's is blank.
    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "NPI = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(3) & "' " & _
          "and (NPI is null or NPI = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "[82_NPI] = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(3) & "' " & _
          "and ([82_NPI] is null or [82_NPI] = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20130926 - end

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = 'MATCHED' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(3) & "' " & _
          "and FA_Country = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130906 - end

End If

GOVTIN.MoveNext
Wend
'20130815 - Tin, first, last, Addr1

'20130815 - Tin, last, first, Addr1_FA
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call HIN_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[82_lAST_ORG],5), " & _
          "left(inbound_EDI_Providers.[82_FIRST], 1), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1_FA], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where (spec_code is null or spec_code = '' or spec_code = ' ') and FA_Country = '' "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 HIN.dbo.All_Providers.[prv_spec1], HIN.dbo.All_Providers.[prv_eff_date], HIN.dbo.All_Providers.[prv_trm_date], HIN.dbo.All_Providers.[PRV_NPI] " & _
          "from HIN.dbo.All_Providers " & _
          "where HIN.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(HIN.dbo.All_Providers.[prv_last_name], 5) = '" & GOVTIN(1) & "' and " & _
          "left(HIN.dbo.All_Providers.[prv_first_name], 1) = '" & GOVTIN(2) & "' and " & _
          "left(HIN.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(3) & "' " & _
          "and HIN.dbo.All_Providers.[prv_spec1] is not null and len(ltrim(rtrim(HIN.dbo.All_Providers.[prv_spec1]))) > 0 "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'20130906
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'HIN', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
    "Left(a.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
    "left(a.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
    "left(a.[ZP4_Addr1_FA], 10) = '" & GOVTIN(3) & "' " & _
    "and a.FA_Country = '' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "

    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    '20130926 - copy NPI from table where inbound's is blank.
    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "NPI = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(3) & "' " & _
          "and (NPI is null or NPI = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "[82_NPI] = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(3) & "' " & _
          "and ([82_NPI] is null or [82_NPI] = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20130926 - end

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = 'MATCHED' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(3) & "' " & _
          "and FA_Country = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If

GOVTIN.MoveNext
Wend
'20130815 - end Tin, last, first, Addr1_FA

'20130815 - Tin, office, Addr1
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call HIN_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[85_lAST_ORG],10), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
          "where spec_code is null or spec_code = '' or spec_code = ' ' " & _
          "and FA_Country = '' "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars

mainQry = "select top 1 HIN.dbo.All_Providers.[prv_spec1], HIN.dbo.All_Providers.[prv_eff_date], HIN.dbo.All_Providers.[prv_trm_date], HIN.dbo.All_Providers.[PRV_NPI] " & _
          "from HIN.dbo.All_Providers " & _
          "where HIN.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(HIN.dbo.All_Providers.[prv_fac/off_name], 10) = '" & GOVTIN(1) & "' and " & _
          "left(HIN.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(2) & "' " & _
          "and HIN.dbo.All_Providers.[prv_spec1] is not null and HIN.dbo.All_Providers.[prv_spec1] <> '' and HIN.dbo.All_Providers.[prv_spec1] <> ' ' "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'20130906
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'HIN', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
    "Left(a.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
    "left(a.[ZP4_Addr1], 10) = '" & GOVTIN(2) & "' " & _
    "and a.FA_Country = '' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    '20130926 - copy NPI from table where inbound's is blank.
    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "NPI = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(2) & "' " & _
          "and (NPI is null or NPI = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "[82_NPI] = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(2) & "' " & _
          "and ([82_NPI] is null or [82_NPI] = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20130926 - end

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = 'MATCHED' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(2) & "' " & _
          "and " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.FA_Country = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130906 - end
End If

GOVTIN.MoveNext
Wend
'20130815 - Tin, office, Addr1

'20130815 - Tin, office, Addr1_FA
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call HIN_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[85_lAST_ORG],10), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1_FA], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
          "where spec_code is null or spec_code = '' or spec_code = ' ' " & _
          "and FA_Country = ''"

GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars

mainQry = "select top 1 HIN.dbo.All_Providers.[prv_spec1], HIN.dbo.All_Providers.[prv_eff_date], HIN.dbo.All_Providers.[prv_trm_date], HIN.dbo.All_Providers.[PRV_NPI] " & _
          "from HIN.dbo.All_Providers " & _
          "where HIN.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(HIN.dbo.All_Providers.[prv_fac/off_name], 10) = '" & GOVTIN(1) & "' and " & _
          "left(HIN.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(2) & "' " & _
          "and HIN.dbo.All_Providers.[prv_spec1] is not null and HIN.dbo.All_Providers.[prv_spec1] <> '' and HIN.dbo.All_Providers.[prv_spec1] <> ' ' "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'HIN', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
    "Left(a.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
    "left(a.[ZP4_Addr1_FA], 10) = '" & GOVTIN(2) & "' " & _
    "and a.FA_Country = '' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

        '20130926 - copy NPI from table where inbound's is blank.
    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "NPI = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(2) & "' " & _
          "and (NPI is null or NPI = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "[82_NPI] = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(2) & "' " & _
          "and ([82_NPI] is null or [82_NPI] = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20130926 - end

     mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = 'MATCHED' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(2) & "' " & _
          "and " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.FA_Country = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If

GOVTIN.MoveNext
Wend
'20130815 - end Tin, office, Addr1_FA

'20130815 - NPI = NPI
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call HIN_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
'mainQry = "select NPI from " & STRCLIENT_CODE & ".dbo.outbound_edi_providers "
mainQry = "select distinct [NPI] from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
          "where (spec_code is null or spec_code = '' or spec_code = ' ') " & _
          "and FA_Country = ''"
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 HIN.dbo.All_Providers.[prv_spec1], HIN.dbo.All_Providers.[prv_eff_date], HIN.dbo.All_Providers.[prv_trm_date] " & _
          "from HIN.dbo.All_Providers " & _
          "where HIN.dbo.All_Providers.prv_npi = '" & GOVTIN(0) & "' " & _
          "and HIN.dbo.All_Providers.[prv_spec1] is not null and HIN.dbo.All_Providers.[prv_spec1] <> '' and HIN.dbo.All_Providers.[prv_spec1] <> ' ' "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'HIN', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[NPI] = '" & GOVTIN(0) & "' " & _
    "and a.[FA_Country] = '' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

     mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = 'MATCHED' " & _
            "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[NPI] = '" & GOVTIN(0) & "' AND " & _
          "" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.FA_Country = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20130815 - end NPI = NPI
End Function
Function External_HUT165_Database_Specs_on_import()
'we changed this to outbound
'20130805 - lets keeps the same names that we use for GOV'T NPI
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = '' where FA_Country = 'MATCHED' "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

'20130815 - BLI = bli id
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call HUT_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
'20131018
'mainQry = "select distinct BLI_ID from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where (spec_code is null or spec_code = '' or spec_code = ' ') and FA_Country = '' "
mainQry = "select distinct BLI_ID from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where FA_Country = '' "

GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 HUT.dbo.All_Providers.[prv_spec1], HUT.dbo.All_Providers.[prv_eff_date], HUT.dbo.All_Providers.[prv_trm_date], HUT.dbo.All_Providers.[PRV_NPI] " & _
          "from HUT.dbo.All_Providers " & _
          "where HUT.dbo.All_Providers.prv_prov_id = '" & GOVTIN(0) & "' " & _
          "and HUT.dbo.All_Providers.[prv_spec1] is not null and HUT.dbo.All_Providers.[prv_spec1] <> '' and HUT.dbo.All_Providers.[prv_spec1] <> ' ' "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'HUT', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[bli_id] = '" & GOVTIN(0) & "' " & _
    "and a.FA_Country = '' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    '20130926 - copy NPI from table where inbound's is blank.
    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "NPI = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[bli_id] = '" & GOVTIN(0) & "' " & _
          "and (NPI is null or NPI = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "[82_NPI] = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[bli_id] = '" & GOVTIN(0) & "' " & _
          "and ([82_NPI] is null or [82_NPI] = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20130926 - end

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = 'MATCHED' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[bli_id] = '" & GOVTIN(0) & "' " & _
          "and FA_Country = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130906 - end

End If

GOVTIN.MoveNext
Wend
'20130815 - end BLI = bli id

'20130815 - Tin, first, last, Addr1
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call HUT_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[82_lAST_ORG],5), " & _
          "left(inbound_EDI_Providers.[82_FIRST], 1), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
          "where (spec_code is null or spec_code = '' or spec_code = ' ') " & _
          "and FA_Country = ''"
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 HUT.dbo.All_Providers.[prv_spec1], HUT.dbo.All_Providers.[prv_eff_date], HUT.dbo.All_Providers.[prv_trm_date], HUT.dbo.All_Providers.[PRV_NPI] " & _
          "from HUT.dbo.All_Providers " & _
          "where HUT.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(HUT.dbo.All_Providers.[prv_last_name], 5) = '" & GOVTIN(1) & "' and " & _
          "left(HUT.dbo.All_Providers.[prv_first_name], 1) = '" & GOVTIN(2) & "' and " & _
          "left(HUT.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(3) & "' " & _
          "and HUT.dbo.All_Providers.[prv_spec1] is not null and HUT.dbo.All_Providers.[prv_spec1] <> '' and HUT.dbo.All_Providers.[prv_spec1] <> ' ' "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'20130906
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'HUT', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
    "Left(a.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
    "left(a.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
    "left(a.[ZP4_Addr1], 10) = '" & GOVTIN(3) & "' " & _
    "and a.FA_Country = '' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    '20130926 - copy NPI from table where inbound's is blank.
    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "NPI = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(3) & "' " & _
          "and (NPI is null or NPI = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "[82_NPI] = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(3) & "' " & _
          "and ([82_NPI] is null or [82_NPI] = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20130926 - end

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = 'MATCHED' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(3) & "' " & _
          "and FA_Country = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130906 - end

End If

GOVTIN.MoveNext
Wend
'20130815 - Tin, first, last, Addr1

'20130815 - Tin, last, first, Addr1_FA
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call HUT_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[82_lAST_ORG],5), " & _
          "left(inbound_EDI_Providers.[82_FIRST], 1), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1_FA], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where (spec_code is null or spec_code = '' or spec_code = ' ') and FA_Country = '' "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 HUT.dbo.All_Providers.[prv_spec1], HUT.dbo.All_Providers.[prv_eff_date], HUT.dbo.All_Providers.[prv_trm_date], HUT.dbo.All_Providers.[PRV_NPI] " & _
          "from HUT.dbo.All_Providers " & _
          "where HUT.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(HUT.dbo.All_Providers.[prv_last_name], 5) = '" & GOVTIN(1) & "' and " & _
          "left(HUT.dbo.All_Providers.[prv_first_name], 1) = '" & GOVTIN(2) & "' and " & _
          "left(HUT.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(3) & "' " & _
          "and HUT.dbo.All_Providers.[prv_spec1] is not null and len(ltrim(rtrim(HUT.dbo.All_Providers.[prv_spec1]))) > 0 "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'20130906
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'HUT', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
    "Left(a.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
    "left(a.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
    "left(a.[ZP4_Addr1_FA], 10) = '" & GOVTIN(3) & "' " & _
    "and a.FA_Country = '' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "

    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    '20130926 - copy NPI from table where inbound's is blank.
    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "NPI = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(3) & "' " & _
          "and (NPI is null or NPI = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "[82_NPI] = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(3) & "' " & _
          "and ([82_NPI] is null or [82_NPI] = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20130926 - end

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = 'MATCHED' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_lAST_ORG],5) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_FIRST], 1) = '" & GOVTIN(2) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(3) & "' " & _
          "and FA_Country = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If

GOVTIN.MoveNext
Wend
'20130815 - end Tin, last, first, Addr1_FA

'20130815 - Tin, office, Addr1
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call HUT_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[85_lAST_ORG],10), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
          "where spec_code is null or spec_code = '' or spec_code = ' ' " & _
          "and FA_Country = '' "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars

mainQry = "select top 1 HUT.dbo.All_Providers.[prv_spec1], HUT.dbo.All_Providers.[prv_eff_date], HUT.dbo.All_Providers.[prv_trm_date], HUT.dbo.All_Providers.[PRV_NPI] " & _
          "from HUT.dbo.All_Providers " & _
          "where HUT.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(HUT.dbo.All_Providers.[prv_fac/off_name], 10) = '" & GOVTIN(1) & "' and " & _
          "left(HUT.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(2) & "' " & _
          "and HUT.dbo.All_Providers.[prv_spec1] is not null and HUT.dbo.All_Providers.[prv_spec1] <> '' and HUT.dbo.All_Providers.[prv_spec1] <> ' ' "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'20130906
mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'HUT', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
    "Left(a.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
    "left(a.[ZP4_Addr1], 10) = '" & GOVTIN(2) & "' " & _
    "and a.FA_Country = '' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    '20130926 - copy NPI from table where inbound's is blank.
    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "NPI = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(2) & "' " & _
          "and (NPI is null or NPI = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "[82_NPI] = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(2) & "' " & _
          "and ([82_NPI] is null or [82_NPI] = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20130926 - end

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = 'MATCHED' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1], 10) = '" & GOVTIN(2) & "' " & _
          "and " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.FA_Country = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20130906 - end
End If

GOVTIN.MoveNext
Wend
'20130815 - Tin, office, Addr1

'20130815 - Tin, office, Addr1_FA
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call HUT_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select distinct [85_SSN_TIN], " & _
          "Left(inbound_EDI_Providers.[85_lAST_ORG],10), " & _
          "left(inbound_EDI_Providers.[ZP4_Addr1_FA], 10), " & _
          "inbound_EDI_Providers.[spec_code] " & _
          "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
          "where spec_code is null or spec_code = '' or spec_code = ' ' " & _
          "and FA_Country = ''"

GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars

mainQry = "select top 1 HUT.dbo.All_Providers.[prv_spec1], HUT.dbo.All_Providers.[prv_eff_date], HUT.dbo.All_Providers.[prv_trm_date], HUT.dbo.All_Providers.[PRV_NPI] " & _
          "from HUT.dbo.All_Providers " & _
          "where HUT.dbo.All_Providers.[prv_TIN] = '" & GOVTIN(0) & "' and " & _
          "left(HUT.dbo.All_Providers.[prv_fac/off_name], 10) = '" & GOVTIN(1) & "' and " & _
          "left(HUT.dbo.All_Providers.[prv_Addr1], 10) = '" & GOVTIN(2) & "' " & _
          "and HUT.dbo.All_Providers.[prv_spec1] is not null and HUT.dbo.All_Providers.[prv_spec1] <> '' and HUT.dbo.All_Providers.[prv_spec1] <> ' ' "

GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'          len(ACS158.dbo." & flgPPO_Routing & ".PRV_FIRST_NAME) > '0'
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'HUT', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
    "Left(a.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
    "left(a.[ZP4_Addr1_FA], 10) = '" & GOVTIN(2) & "' " & _
    "and a.FA_Country = '' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

        '20130926 - copy NPI from table where inbound's is blank.
    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "NPI = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(2) & "' " & _
          "and (NPI is null or NPI = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

    mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "[82_NPI] = '" & GOV_Values(3) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(2) & "' " & _
          "and ([82_NPI] is null or [82_NPI] = '') and FA_Country = 'Added' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    '20130926 - end

     mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = 'MATCHED' " & _
          "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_SSN_TIN] = '" & GOVTIN(0) & "' AND " & _
          "Left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_lAST_ORG],10) = '" & GOVTIN(1) & "' AND " & _
          "left(" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[ZP4_Addr1_FA], 10) = '" & GOVTIN(2) & "' " & _
          "and " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.FA_Country = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

End If

GOVTIN.MoveNext
Wend
'20130815 - end Tin, office, Addr1_FA

'20130815 - NPI = NPI
If npConn.State = adStateOpen Then npConn.Close
'Call GOVNPI_Conn
Call HUT_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
'mainQry = "select NPI from " & STRCLIENT_CODE & ".dbo.outbound_edi_providers "
mainQry = "select distinct [NPI] from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
          "where (spec_code is null or spec_code = '' or spec_code = ' ') " & _
          "and FA_Country = ''"
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select top 1 HUT.dbo.All_Providers.[prv_spec1], HUT.dbo.All_Providers.[prv_eff_date], HUT.dbo.All_Providers.[prv_trm_date] " & _
          "from HUT.dbo.All_Providers " & _
          "where HUT.dbo.All_Providers.prv_npi = '" & GOVTIN(0) & "' " & _
          "and HUT.dbo.All_Providers.[prv_spec1] is not null and HUT.dbo.All_Providers.[prv_spec1] <> '' and HUT.dbo.All_Providers.[prv_spec1] <> ' ' "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers ON " & _
    "INSERT INTO " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
    "(Sub_Entity_Code, Sub_Type, Sub_Name, Sub_ID_Code_Qual, Sub_ID_Code, Sub_Entity_Code40, Sub_Type40, Sub_Name40, Sub_ID_Code_Qual40, Sub_ID_Code40, Tel_Number, Fax_Number, [85_Entity_ID_Code], [85_Type], [85_Last_org], [85_First], [85_Middle], [85_Prefix], [85_Suffix], [85_ID_Code_Qual], [85_SSN_TIN], [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], [85_Country], BLI_ID, Claim_Num, [82_Entity_ID_Code], " & _
    "[82_Type], [82_Last_org], [82_First], [82_Middle], [82_Prefix], [82_Suffix], PRV_Degree, Spec_Code, Medicare_Number, Medicaid_Number, UPIN_Number, Effective_Date, Termination_Date, PPO_Code, FA_Entity_ID_Code, FA_Type, FA_Last_Org, FA_Addr1, FA_Addr2, FA_City, FA_State, FA_Zip, FA_Country, Pos, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_leftovers, ZP4_DPVConfirm, ZP4_Addr2, " & _
    "ZP4_Errors, BLI_Key, ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_County_FA, ZP4_leftovers_FA, ZP4_DPVConfirm_FA, ZP4_Errors_FA, Client_code, In_file, Net_Pay, Discount, HCP13Segment, CheckExternal, Err_type, Err_resolution, BLI_last_org, HCP01, Service_From, Service_To, Original_PPO, RefF8, RefEI, RefSY, NPI, PPO_Plan, pricing, panel, sched, dtype, drate, contract, contract2, " & _
    "contract_style, Release_Flag, Lookup_Result, PPO_Sent, Match_Date, Match_File, Match_Net, Match_PRV, NetChoice, Srule, COB, No_Loc, Ref_Count, NM187, HCP04, Pay_To, NM185_Pos, [82_NPI], LMX_Tax_Type, Office_Sent, REF_D9) " & _
    "select a.Sub_Entity_Code, a.Sub_Type, a.Sub_Name, a.Sub_ID_Code_Qual, a.Sub_ID_Code, a.Sub_Entity_Code40, a.Sub_Type40, a.Sub_Name40, a.Sub_ID_Code_Qual40, a.Sub_ID_Code40, a.Tel_Number, a.Fax_Number,  " & _
    "a.[85_Entity_ID_Code], a.[85_Type], a.[85_Last_org], a.[85_First], a.[85_Middle], a.[85_Prefix], a.[85_Suffix], a.[85_ID_Code_Qual], a.[85_SSN_TIN], a.[85_Addr1], a.[85_Addr2], a.[85_City], a.[85_State], a.[85_Zip], a.[85_Country], " & _
    "a.BLI_ID, a.Claim_Num, a.[82_Entity_ID_Code], a.[82_Type], a.[82_Last_org], a.[82_First], a.[82_Middle], a.[82_Prefix], a.[82_Suffix], a.PRV_Degree, '" & GOV_Values(0) & "', a.Medicare_Number, a.Medicaid_Number, a.UPIN_Number, '" & GOV_Values(1) & "', '" & GOV_Values(2) & "',  " & _
    "'HUT', a.FA_Entity_ID_Code, a.FA_Type, a.FA_Last_Org, a.FA_Addr1, a.FA_Addr2, a.FA_City, a.FA_State, a.FA_Zip, 'Added', a.Pos, a.ZP4_Addr1, a.ZP4_City, a.ZP4_State, a.ZP4_Zip, a.ZP4_Zip4, a.ZP4_County,  " & _
    "a.ZP4_leftovers, a.ZP4_DPVConfirm, a.ZP4_Addr2, a.ZP4_Errors, a.BLI_Key, a.ZP4_Addr1_FA, a.ZP4_City_FA, a.ZP4_State_FA, a.ZP4_Zip_FA, a.ZP4_Zip4_FA, a.ZP4_County_FA, a.ZP4_leftovers_FA, a.ZP4_DPVConfirm_FA, a.ZP4_Errors_FA,  " & _
    "a.Client_code, a.In_file, a.Net_Pay, a.Discount, a.HCP13Segment, a.CheckExternal, a.Err_type, a.Err_resolution, a.BLI_last_org, a.HCP01, a.Service_From, 'FA_1', a.Original_PPO, a.RefF8, a.RefEI, a.RefSY,  " & _
    "a.NPI, a.PPO_Plan, a.pricing, a.panel, a.sched, a.dtype, a.drate, a.contract, a.contract2, a.contract_style, a.Release_Flag, a.Lookup_Result, a.PPO_Sent, a.Match_Date, a.Match_File, a.Match_Net, a.Match_PRV,  " & _
    "a.NetChoice, a.Srule, a.COB, a.No_Loc , a.Ref_Count, a.NM187, a.HCP04, a.Pay_To, a.NM185_Pos, a.[82_NPI], a.LMX_Tax_Type, a.Office_Sent, a.Ref_D9 " & _
    "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers a " & _
    "where a.[NPI] = '" & GOVTIN(0) & "' " & _
    "and a.[FA_Country] = '' " & _
    "SET IDENTITY_INSERT " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers OFF "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)

     mainQry = "update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set " & _
          "FA_Country = 'MATCHED' " & _
            "where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[NPI] = '" & GOVTIN(0) & "' AND " & _
          "" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.FA_Country = '' "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend
'20130815 - end NPI = NPI
End Function
Function External_GOVNPI_027_Database_specs_on_import()
'20130520
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

'20130813 - start
'clearing out where we dont have a match
        mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.spec_code = '' where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.spec_code not in (Select spec_inbound_spec FROM " & _
            "surehit.dbo.Specialty_code where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.Spec_Code = surehit.dbo.Specialty_code.Spec_Inbound_Spec " & _
            "and surehit.dbo.Specialty_code.spec_client_code = '" & STRCLIENT_CODE & "' ) "
        x = ExecuteSQL2(mainQry, spErr, sqlRow)

        'start - blank where we xref to blank or null
        SQL = "UPDATE a SET a.Spec_Code = b.Spec_Outbound_Spec " & _
              "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers a " & _
                    "INNER JOIN Specialty_code b " & _
                    "ON a.Spec_Code = b.Spec_Inbound_Spec " & _
                    "AND a.client_code = b.spec_client_code " & _
                    "WHERE b.Spec_Outbound_Spec is null or len(rtrim(ltrim(b.Spec_Outbound_Spec))) = 0 "
        x = ExecuteSQL2(SQL, spErr, sqlRow)
        'end
'20130813 - end

If UCase(STRCLIENT_CODE) = "BENESYS" Then
If npConn.State = adStateOpen Then npConn.Close
Call GOVNPI_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select NPI from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select Gov_NPI.dbo.Government_NPI.[spec_code_1] " & _
          "from gov_npi.dbo.government_npi " & _
          "where gov_npi.dbo.government_npi.npi = '" & GOVTIN(0) & "' "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[NPI] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend

End If
'End If
'20130520 end

'20130520 - we should be good with the query above now, hitting the correct table, the one
'that is updated monthly.  4+ million recs.

'        '20130215 - we are now hitting the NPI_Taxonomy table to populate Spec Codes based on the NPI_Taxonomy codes
'        SQL = "update a set a.[spec_code] = b.[CodeValue] " & _
'              "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers a " & _
'              "INNER JOIN surehit.dbo.NPI_Taxonomy b ON a.[NPI] = b.[NPI] " & _
'              "where (a.[spec_code] is null or LEN(a.[spec_code]) = '0')"
'        x = ExecuteSQL2(SQL, spErr, sqlRow)
        'end 20130104
End Function
Function External_142_CFC_Spec_Xref()
'20130520
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

If UCase(STRCLIENT_CODE) = "NCAS142" Then
If npConn.State = adStateOpen Then npConn.Close
Call Grandslam_Conn

'20140114 - adding 027 to codes to match to.
If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select spec_code from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers where PPO_Code in ('143','144','170','172','027') "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select PPOPRG.dbo.Table_Specialty.[spec_convert_spec]" & _
          "from PPOPRG.dbo.Table_Specialty " & _
          "where PPOPRG.dbo.Table_Specialty.[spec_ppo_spec] = '" & GOVTIN(0) & "' " & _
          "and (PPOPRG.dbo.Table_Specialty.spec_client = '142' and spec_ppo_code = 'CFC') "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'20140113 added lookup_result as holder to make sure it gets updated only once.
mainQry = "update " & STRCLIENT_CODE & ".dbo.secondary_edi_providers set " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.[spec_code] = '" & GOV_Values(0) & "', " & _
          " " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.[lookup_result] = " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.[spec_code] " & _
          "where " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.PPO_Code in ('143','144','170','172','027') and " & _
          " " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.[spec_code] = '" & GOVTIN(0) & "' " & _
          "and " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.[lookup_result] is null "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend

End If
'End If

End Function
Function External_142_CFD_Spec_Xref()
'20130520
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

If UCase(STRCLIENT_CODE) = "NCAS142" Then
If npConn.State = adStateOpen Then npConn.Close
Call Grandslam_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select spec_code from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers where PPO_Code in ('1263','1264','1265','1266') "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select PPOPRG.dbo.Table_Specialty.[spec_convert_spec]" & _
          "from PPOPRG.dbo.Table_Specialty " & _
          "where PPOPRG.dbo.Table_Specialty.[spec_ppo_spec] = '" & GOVTIN(0) & "' " & _
          "and (PPOPRG.dbo.Table_Specialty.spec_client = '142' and spec_ppo_code = 'CFD') "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'20140113 added lookup_result as holder to make sure it gets updated only once.
mainQry = "update " & STRCLIENT_CODE & ".dbo.secondary_edi_providers set " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.[spec_code] = '" & GOV_Values(0) & "', " & _
          " " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.[lookup_result] = " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.[spec_code] " & _
          "where " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.PPO_Code in ('1263','1264','1265','1266') and " & _
          "" & STRCLIENT_CODE & ".dbo.secondary_edi_providers.[spec_code] = '" & GOVTIN(0) & "' " & _
          "and " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.[lookup_result] is null "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend

End If
'End If

End Function
Function External_142_DMX_Spec_Xref()
'20130520
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

If UCase(STRCLIENT_CODE) = "NCAS142" Then
If npConn.State = adStateOpen Then npConn.Close
Call Grandslam_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select spec_code from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers where PPO_Code in ('122') "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select PPOPRG.dbo.Table_Specialty.[spec_convert_spec]" & _
          "from PPOPRG.dbo.Table_Specialty " & _
          "where PPOPRG.dbo.Table_Specialty.[spec_ppo_spec] = '" & GOVTIN(0) & "' " & _
          "and (PPOPRG.dbo.Table_Specialty.spec_client = '142' and spec_ppo_code = 'DMX') "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then


'20140113 added lookup_result as holder to make sure it gets updated only once.
'mainQry = "update " & STRCLIENT_CODE & ".dbo.secondary_edi_providers set " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.PPO_Code in ('122') and " & _
          "" & STRCLIENT_CODE & ".dbo.secondary_edi_providers.[spec_code] = '" & GOVTIN(0) & "' "
mainQry = "update " & STRCLIENT_CODE & ".dbo.secondary_edi_providers set " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.[spec_code] = '" & GOV_Values(0) & "', " & _
          " " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.[lookup_result] = " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.[spec_code] " & _
          "where " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.PPO_Code in ('122') and " & _
          "" & STRCLIENT_CODE & ".dbo.secondary_edi_providers.[spec_code] = '" & GOVTIN(0) & "' " & _
          "and " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.[lookup_result] is null "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend

End If
'End If

End Function
Function External_142_LFB_Spec_Xref()
'20130520
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

If UCase(STRCLIENT_CODE) = "NCAS142" Then
If npConn.State = adStateOpen Then npConn.Close
Call Grandslam_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select spec_code from " & STRCLIENT_CODE & ".dbo.secondary_edi_providers where PPO_Code in ('223') "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select PPOPRG.dbo.Table_Specialty.[spec_convert_spec]" & _
          "from PPOPRG.dbo.Table_Specialty " & _
          "where PPOPRG.dbo.Table_Specialty.[spec_ppo_spec] = '" & GOVTIN(0) & "' " & _
          "and (PPOPRG.dbo.Table_Specialty.spec_client = '142' and spec_ppo_code = 'LFB') "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'20140113 added lookup_result as holder to make sure it gets updated only once.
'mainQry = "update " & STRCLIENT_CODE & ".dbo.secondary_edi_providers set " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.PPO_Code in ('223') and " & _
          "" & STRCLIENT_CODE & ".dbo.secondary_edi_providers.[spec_code] = '" & GOVTIN(0) & "' "

mainQry = "update " & STRCLIENT_CODE & ".dbo.secondary_edi_providers set " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.[spec_code] = '" & GOV_Values(0) & "', " & _
          " " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.[lookup_result] = " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.[spec_code] " & _
          "where " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.PPO_Code in ('223') and " & _
          "" & STRCLIENT_CODE & ".dbo.secondary_edi_providers.[spec_code] = '" & GOVTIN(0) & "' " & _
          "and " & STRCLIENT_CODE & ".dbo.secondary_edi_providers.[lookup_result] is null "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend

End If
'End If

End Function
Function External_027_CAP_Spec_Xref()
'20130520
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

If UCase(STRCLIENT_CODE) = "BENESYS" Then
If npConn.State = adStateOpen Then npConn.Close
Call Grandslam_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select spec_code from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where PPO_Code = 'CAP' "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select PPOPRG.dbo.Table_Specialty.[spec_convert_spec]" & _
          "from PPOPRG.dbo.Table_Specialty " & _
          "where PPOPRG.dbo.Table_Specialty.[spec_ppo_spec] = '" & GOVTIN(0) & "' " & _
          "and (PPOPRG.dbo.Table_Specialty.spec_client = '027' and spec_ppo_code = 'CAP') "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.PPO_Code = 'CAP' and " & _
          "" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOVTIN(0) & "' "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend

End If
'End If

End Function
Function External_027_MUL_Spec_Xref()
'20130520
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

If UCase(STRCLIENT_CODE) = "BENESYS" Then
If npConn.State = adStateOpen Then npConn.Close
Call Grandslam_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select spec_code from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where PPO_Code = 'MUL' "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select PPOPRG.dbo.Table_Specialty.[spec_convert_spec]" & _
          "from PPOPRG.dbo.Table_Specialty " & _
          "where PPOPRG.dbo.Table_Specialty.[spec_ppo_spec] = '" & GOVTIN(0) & "' " & _
          "and (PPOPRG.dbo.Table_Specialty.spec_client = '027' and spec_ppo_code = 'MUL') "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.PPO_Code = 'MUL' and " & _
          "" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] =  '" & GOVTIN(0) & "' "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend

End If
'End If

End Function
Function External_027_PHCS_Spec_Xref()
'20130520
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

If UCase(STRCLIENT_CODE) = "BENESYS" Then
If npConn.State = adStateOpen Then npConn.Close
Call Grandslam_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select spec_code from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where PPO_Code = 'PHC' "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select PPOPRG.dbo.Table_Specialty.[spec_convert_spec]" & _
          "from PPOPRG.dbo.Table_Specialty " & _
          "where PPOPRG.dbo.Table_Specialty.[spec_ppo_spec] = '" & GOVTIN(0) & "' " & _
          "and (PPOPRG.dbo.Table_Specialty.spec_client = '027' and spec_ppo_code = 'PHC') "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.PPO_Code = 'PHC' and " & _
          "" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] =  '" & GOVTIN(0) & "' "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend

End If
'End If

End Function
Function External_165_CAP_Spec_Xref()
'20130520
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

If UCase(STRCLIENT_CODE) = "MBA165" Then
If npConn.State = adStateOpen Then npConn.Close
Call Grandslam_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select spec_code from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where PPO_Code = 'CAP' "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select PPOPRG.dbo.Table_Specialty.[spec_convert_spec]" & _
          "from PPOPRG.dbo.Table_Specialty " & _
          "where PPOPRG.dbo.Table_Specialty.[spec_ppo_spec] = '" & GOVTIN(0) & "' " & _
          "and (PPOPRG.dbo.Table_Specialty.spec_client = '165' and spec_ppo_code = 'CAP') "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.PPO_Code = 'CAP' and " & _
          "" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOVTIN(0) & "' "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend

End If
'End If

End Function
Function External_165_CAP_Spec_Xref_over_2()
'20130520
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

If UCase(STRCLIENT_CODE) = "MBA165" Then
If npConn.State = adStateOpen Then npConn.Close
Call Grandslam_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select spec_code from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where PPO_Code = 'CAP' and len(spec_code) > 2 "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select PPOPRG.dbo.Table_Specialty.[spec_convert_spec]" & _
          "from PPOPRG.dbo.Table_Specialty " & _
          "where PPOPRG.dbo.Table_Specialty.[spec_ppo_spec] = '" & GOVTIN(0) & "' " & _
          "and (PPOPRG.dbo.Table_Specialty.spec_client = '165' and spec_ppo_code = 'CAP') "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.PPO_Code = 'CAP' and " & _
          "" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOVTIN(0) & "' "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend

End If
'End If

End Function
Function External_165_MUL_Spec_Xref()
'20130520
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

If UCase(STRCLIENT_CODE) = "MBA165" Then
If npConn.State = adStateOpen Then npConn.Close
Call Grandslam_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select spec_code from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where PPO_Code = 'MUL' "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select PPOPRG.dbo.Table_Specialty.[spec_convert_spec]" & _
          "from PPOPRG.dbo.Table_Specialty " & _
          "where PPOPRG.dbo.Table_Specialty.[spec_ppo_spec] = '" & GOVTIN(0) & "' " & _
          "and (PPOPRG.dbo.Table_Specialty.spec_client = '165' and spec_ppo_code = 'MUL') "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.PPO_Code = 'MUL' and " & _
          "" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] =  '" & GOVTIN(0) & "' "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend

End If
'End If

End Function
Function External_165_MUL_Spec_Xref_over_2()
'20130520
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

If UCase(STRCLIENT_CODE) = "MBA165" Then
If npConn.State = adStateOpen Then npConn.Close
Call Grandslam_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select spec_code from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where PPO_Code = 'MUL' and len(spec_code) > 2 "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select PPOPRG.dbo.Table_Specialty.[spec_convert_spec]" & _
          "from PPOPRG.dbo.Table_Specialty " & _
          "where PPOPRG.dbo.Table_Specialty.[spec_ppo_spec] = '" & GOVTIN(0) & "' " & _
          "and (PPOPRG.dbo.Table_Specialty.spec_client = '165' and spec_ppo_code = 'MUL') "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.PPO_Code = 'MUL' and " & _
          "" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] =  '" & GOVTIN(0) & "' "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend

End If
'End If

End Function
Function External_165_PHCS_Spec_Xref()
'20130520
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

If UCase(STRCLIENT_CODE) = "MBA165" Then
If npConn.State = adStateOpen Then npConn.Close
Call Grandslam_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select spec_code from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where PPO_Code = 'PHC' "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select PPOPRG.dbo.Table_Specialty.[spec_convert_spec]" & _
          "from PPOPRG.dbo.Table_Specialty " & _
          "where PPOPRG.dbo.Table_Specialty.[spec_ppo_spec] = '" & GOVTIN(0) & "' " & _
          "and (PPOPRG.dbo.Table_Specialty.spec_client = '165' and spec_ppo_code = 'PHC') "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.PPO_Code = 'PHC' and " & _
          "" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] =  '" & GOVTIN(0) & "' "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend

End If
'End If

End Function
Function External_165_PHCS_Spec_Xref_over_2()
'20130520
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

If UCase(STRCLIENT_CODE) = "MBA165" Then
If npConn.State = adStateOpen Then npConn.Close
Call Grandslam_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select spec_code from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where PPO_Code = 'PHC' and len(spec_code) > 2 "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select PPOPRG.dbo.Table_Specialty.[spec_convert_spec]" & _
          "from PPOPRG.dbo.Table_Specialty " & _
          "where PPOPRG.dbo.Table_Specialty.[spec_ppo_spec] = '" & GOVTIN(0) & "' " & _
          "and (PPOPRG.dbo.Table_Specialty.spec_client = '165' and spec_ppo_code = 'PHC') "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.PPO_Code = 'PHC' and " & _
          "" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] =  '" & GOVTIN(0) & "' "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend

End If
'End If

End Function
Function External_165_IDP_Spec_Xref()
'20130520
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

If UCase(STRCLIENT_CODE) = "MBA165" Then
If npConn.State = adStateOpen Then npConn.Close
Call Grandslam_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select spec_code from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where PPO_Code = 'IDP' "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select PPOPRG.dbo.Table_Specialty.[spec_convert_spec]" & _
          "from PPOPRG.dbo.Table_Specialty " & _
          "where PPOPRG.dbo.Table_Specialty.[spec_ppo_spec] = '" & GOVTIN(0) & "' " & _
          "and (PPOPRG.dbo.Table_Specialty.spec_client = '165' and spec_ppo_code = 'IDP') "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.PPO_Code = 'IDP' and " & _
          "" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] =  '" & GOVTIN(0) & "' "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend

End If
'End If

End Function
Function External_165_IDP_Spec_Xref_over_2()
'20130520
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

If UCase(STRCLIENT_CODE) = "MBA165" Then
If npConn.State = adStateOpen Then npConn.Close
Call Grandslam_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select spec_code from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where PPO_Code = 'IDP' and len(spec_code) > 2 "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select PPOPRG.dbo.Table_Specialty.[spec_convert_spec]" & _
          "from PPOPRG.dbo.Table_Specialty " & _
          "where PPOPRG.dbo.Table_Specialty.[spec_ppo_spec] = '" & GOVTIN(0) & "' " & _
          "and (PPOPRG.dbo.Table_Specialty.spec_client = '165' and spec_ppo_code = 'IDP') "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.PPO_Code = 'IDP' and " & _
          "" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] =  '" & GOVTIN(0) & "' "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend

End If
'End If

End Function
Function External_165_Conn_Spec_Xref()
'20130520
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

If UCase(STRCLIENT_CODE) = "MBA165" Then
If npConn.State = adStateOpen Then npConn.Close
Call Grandslam_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select spec_code from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where PPO_Code = 'CONN' "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
'20131018 - changed CONN to CON below since thats what it is called in the external table.
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select PPOPRG.dbo.Table_Specialty.[spec_convert_spec]" & _
          "from PPOPRG.dbo.Table_Specialty " & _
          "where PPOPRG.dbo.Table_Specialty.[spec_ppo_spec] = '" & GOVTIN(0) & "' " & _
          "and (PPOPRG.dbo.Table_Specialty.spec_client = '165' and spec_ppo_code = 'CON') "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.PPO_Code = 'CONN' and " & _
          "" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] =  '" & GOVTIN(0) & "' "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend

End If
'End If

End Function
Function External_165_Conn_Spec_Xref_over_2()
'20130520
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

If UCase(STRCLIENT_CODE) = "MBA165" Then
If npConn.State = adStateOpen Then npConn.Close
Call Grandslam_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select spec_code from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where PPO_Code = 'CONN' and len(spec_code) > 2 "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
'20131018 - changed CONN to CON below since thats what it is called in the external table.
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select PPOPRG.dbo.Table_Specialty.[spec_convert_spec]" & _
          "from PPOPRG.dbo.Table_Specialty " & _
          "where PPOPRG.dbo.Table_Specialty.[spec_ppo_spec] = '" & GOVTIN(0) & "' " & _
          "and (PPOPRG.dbo.Table_Specialty.spec_client = '165' and spec_ppo_code = 'CON') "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.PPO_Code = 'CONN' and " & _
          "" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] =  '" & GOVTIN(0) & "' "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend

End If
'End If

End Function
Function External_165_HIN_Spec_Xref()
'20130520
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

If UCase(STRCLIENT_CODE) = "MBA165" Then
If npConn.State = adStateOpen Then npConn.Close
Call Grandslam_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select spec_code from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where PPO_Code = 'HIN' "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select PPOPRG.dbo.Table_Specialty.[spec_convert_spec]" & _
          "from PPOPRG.dbo.Table_Specialty " & _
          "where PPOPRG.dbo.Table_Specialty.[spec_ppo_spec] = '" & GOVTIN(0) & "' " & _
          "and (PPOPRG.dbo.Table_Specialty.spec_client = '165' and spec_ppo_code = 'HIN') "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.PPO_Code = 'HIN' and " & _
          "" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] =  '" & GOVTIN(0) & "' "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend

End If
'End If

End Function
Function External_165_HIN_Spec_Xref_over_2()
'20130520
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

If UCase(STRCLIENT_CODE) = "MBA165" Then
If npConn.State = adStateOpen Then npConn.Close
Call Grandslam_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select spec_code from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where PPO_Code = 'HIN' and len(spec_code) > 2 "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select PPOPRG.dbo.Table_Specialty.[spec_convert_spec]" & _
          "from PPOPRG.dbo.Table_Specialty " & _
          "where PPOPRG.dbo.Table_Specialty.[spec_ppo_spec] = '" & GOVTIN(0) & "' " & _
          "and (PPOPRG.dbo.Table_Specialty.spec_client = '165' and spec_ppo_code = 'HIN') "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.PPO_Code = 'HIN' and " & _
          "" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] =  '" & GOVTIN(0) & "' "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend

End If
'End If

End Function
Function External_165_HUT_Spec_Xref()
'20130520
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

If UCase(STRCLIENT_CODE) = "MBA165" Then
If npConn.State = adStateOpen Then npConn.Close
Call Grandslam_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select spec_code from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where PPO_Code = 'HUT' "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select PPOPRG.dbo.Table_Specialty.[spec_convert_spec]" & _
          "from PPOPRG.dbo.Table_Specialty " & _
          "where PPOPRG.dbo.Table_Specialty.[spec_ppo_spec] = '" & GOVTIN(0) & "' " & _
          "and (PPOPRG.dbo.Table_Specialty.spec_client = '165' and spec_ppo_code = 'HUT') "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.PPO_Code = 'HUT' and " & _
          "" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] =  '" & GOVTIN(0) & "' "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend

End If
'End If

End Function
Function External_165_HUT_Spec_Xref_over_2()
'20130520
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

If UCase(STRCLIENT_CODE) = "MBA165" Then
If npConn.State = adStateOpen Then npConn.Close
Call Grandslam_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select spec_code from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where PPO_Code = 'HUT' and len(spec_code) > 2 "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select PPOPRG.dbo.Table_Specialty.[spec_convert_spec]" & _
          "from PPOPRG.dbo.Table_Specialty " & _
          "where PPOPRG.dbo.Table_Specialty.[spec_ppo_spec] = '" & GOVTIN(0) & "' " & _
          "and (PPOPRG.dbo.Table_Specialty.spec_client = '165' and spec_ppo_code = 'HUT') "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.PPO_Code = 'HUT' and " & _
          "" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] =  '" & GOVTIN(0) & "' "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend

End If
'End If

End Function
Function Delete_NonPar_where_Par()
'20130520
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

If UCase(STRCLIENT_CODE) = "MBA165" Then
'If npConn.State = adStateOpen Then npConn.Close
'Call Grandslam_Conn

'If GOVTIN.State = adStateOpen Then GOVTIN.Close
'mainQry = "select spec_code from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers where PPO_Code = 'HIN' "
'GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

'While Not GOVTIN.EOF
'If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
'mainQry = "select PPOPRG.dbo.Table_Specialty.[spec_convert_spec]" & _
          "from PPOPRG.dbo.Table_Specialty " & _
          "where PPOPRG.dbo.Table_Specialty.[spec_ppo_spec] = '" & GOVTIN(0) & "' " & _
          "and (PPOPRG.dbo.Table_Specialty.spec_client = '165' and spec_ppo_code = 'HIN') "
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
'If Not GOV_Values.EOF Then

mainQry = "delete from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.PPO_Code = 'NonPar' and " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[bli_key] in ( " & _
          "select bli_key from " & STRCLIENT_CODE & ".dbo.inbound_EDI_providers where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code <> 'NonPar' ) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

'GOVTIN.MoveNext
'Wend

'End If
'End If

End Function
Function External_165_CAP_PTTYPE_Xref()
'20130520
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

If UCase(STRCLIENT_CODE) = "MBA165" Then
If npConn.State = adStateOpen Then npConn.Close
Call Grandslam_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select spec1 from " & STRCLIENT_CODE & ".dbo.Luminx1 where " & STRCLIENT_CODE & ".dbo.Luminx1.PPO = 'BS' "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.[ASI_PTType]" & _
          "from PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE " & _
          "where PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.[ASI_Spec] = '" & GOVTIN(0) & "' " & _
          "and (PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.ClientCode = '165') "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'20131018 - orig:
'          "and (PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.ClientCode = '165' and PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.PPOCode = 'CAP') "

'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "update " & STRCLIENT_CODE & ".dbo.Luminx1 set " & STRCLIENT_CODE & ".dbo.Luminx1.[PTE_Type] = '" & GOV_Values(0) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Luminx1.PPO = 'BS' and " & _
          "" & STRCLIENT_CODE & ".dbo.Luminx1.[spec1] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.Luminx1.[PTE_Type] is null or " & STRCLIENT_CODE & ".dbo.Luminx1.[PTE_Type] = '')"
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend

End If
'End If

End Function
Function External_165_CONN_PTTYPE_Xref()
'20130520
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

If UCase(STRCLIENT_CODE) = "MBA165" Then
If npConn.State = adStateOpen Then npConn.Close
Call Grandslam_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select spec1 from " & STRCLIENT_CODE & ".dbo.Luminx1 where " & STRCLIENT_CODE & ".dbo.Luminx1.PPO = 'CD' "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.[ASI_PTType] " & _
          "from PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE " & _
          "where PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.[ASI_Spec] = '" & GOVTIN(0) & "' " & _
          "and (PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.ClientCode = '165') "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'201310118 - orig:
'          "and (PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.ClientCode = '165' and PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.PPOCode = 'CONN') "

'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "update " & STRCLIENT_CODE & ".dbo.Luminx1 set " & STRCLIENT_CODE & ".dbo.Luminx1.[PTE_Type] = '" & GOV_Values(0) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Luminx1.PPO = 'CD' and " & _
          "" & STRCLIENT_CODE & ".dbo.Luminx1.[spec1] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.Luminx1.[PTE_Type] is null or " & STRCLIENT_CODE & ".dbo.Luminx1.[PTE_Type] = '')"
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20131018 - appended above "and (" & STRCLIENT_CODE & ".dbo.Luminx1.[PTE_Type] is null or " & STRCLIENT_CODE & ".dbo.Luminx1.[PTE_Type] = '')"
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend

End If
'End If

End Function
Function External_165_HIN_PTTYPE_Xref()
'20130520
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

If UCase(STRCLIENT_CODE) = "MBA165" Then
If npConn.State = adStateOpen Then npConn.Close
Call Grandslam_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select spec1 from " & STRCLIENT_CODE & ".dbo.Luminx1 where " & STRCLIENT_CODE & ".dbo.Luminx1.PPO = 'HIN' "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.[ASI_PTType]" & _
          "from PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE " & _
          "where PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.[ASI_Spec] = '" & GOVTIN(0) & "' " & _
          "and (PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.ClientCode = '165') "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'20131018 - orig:
'          "and (PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.ClientCode = '165' and PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.PPOCode = 'HIN') "

'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "update " & STRCLIENT_CODE & ".dbo.Luminx1 set " & STRCLIENT_CODE & ".dbo.Luminx1.[PTE_Type] = '" & GOV_Values(0) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Luminx1.PPO = 'HIN' and " & _
          "" & STRCLIENT_CODE & ".dbo.Luminx1.[spec1] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.Luminx1.[PTE_Type] is null or " & STRCLIENT_CODE & ".dbo.Luminx1.[PTE_Type] = '')"
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend

End If
'End If

End Function
Function External_165_IDP_PTTYPE_Xref()
'20130520
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

If UCase(STRCLIENT_CODE) = "MBA165" Then
If npConn.State = adStateOpen Then npConn.Close
Call Grandslam_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select spec1 from " & STRCLIENT_CODE & ".dbo.Luminx1 where " & STRCLIENT_CODE & ".dbo.Luminx1.PPO = 'IPN' "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.[ASI_PTType]" & _
          "from PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE " & _
          "where PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.[ASI_Spec] = '" & GOVTIN(0) & "' " & _
          "and (PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.ClientCode = '165' ) "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'20131018  - orig:
'          "and (PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.ClientCode = '165' and PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.PPOCode = 'IDP') "

'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "update " & STRCLIENT_CODE & ".dbo.Luminx1 set " & STRCLIENT_CODE & ".dbo.Luminx1.[PTE_Type] = '" & GOV_Values(0) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Luminx1.PPO = 'IPN' and " & _
          "" & STRCLIENT_CODE & ".dbo.Luminx1.[spec1] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.Luminx1.[PTE_Type] is null or " & STRCLIENT_CODE & ".dbo.Luminx1.[PTE_Type] = '')"
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend

End If
'End If

End Function
Function External_165_MUL_PTTYPE_Xref()
'20130520
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

If UCase(STRCLIENT_CODE) = "MBA165" Then
If npConn.State = adStateOpen Then npConn.Close
Call Grandslam_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select spec1 from " & STRCLIENT_CODE & ".dbo.Luminx1 where " & STRCLIENT_CODE & ".dbo.Luminx1.PPO = 'MUL1' "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.[ASI_PTType]" & _
          "from PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE " & _
          "where PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.[ASI_Spec] = '" & GOVTIN(0) & "' " & _
          "and (PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.ClientCode = '165') "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'20131018 - orig
'          "and (PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.ClientCode = '165' and PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.PPOCode = 'MUL') "

'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "update " & STRCLIENT_CODE & ".dbo.Luminx1 set " & STRCLIENT_CODE & ".dbo.Luminx1.[PTE_Type] = '" & GOV_Values(0) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Luminx1.PPO = 'MUL1' and " & _
          "" & STRCLIENT_CODE & ".dbo.Luminx1.[spec1] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.Luminx1.[PTE_Type] is null or " & STRCLIENT_CODE & ".dbo.Luminx1.[PTE_Type] = '')"
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend

End If
'End If

End Function
Function External_165_HUT_PTTYPE_Xref()
'20130520
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

If UCase(STRCLIENT_CODE) = "MBA165" Then
If npConn.State = adStateOpen Then npConn.Close
Call Grandslam_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select spec1 from " & STRCLIENT_CODE & ".dbo.Luminx1 where " & STRCLIENT_CODE & ".dbo.Luminx1.PPO = 'HUT' "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.[ASI_PTType]" & _
          "from PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE " & _
          "where PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.[ASI_Spec] = '" & GOVTIN(0) & "' " & _
          "and (PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.ClientCode = '165') "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'20131018
'          "and (PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.ClientCode = '165' and PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.PPOCode = 'PHC') "

'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "update " & STRCLIENT_CODE & ".dbo.Luminx1 set " & STRCLIENT_CODE & ".dbo.Luminx1.[PTE_Type] = '" & GOV_Values(0) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Luminx1.PPO = 'HUT' and " & _
          "" & STRCLIENT_CODE & ".dbo.Luminx1.[spec1] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.Luminx1.[PTE_Type] is null or " & STRCLIENT_CODE & ".dbo.Luminx1.[PTE_Type] = '')"
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend

End If
'End If

End Function
Function External_165_PHC_PTTYPE_Xref()
'20130520
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

If UCase(STRCLIENT_CODE) = "MBA165" Then
If npConn.State = adStateOpen Then npConn.Close
Call Grandslam_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select spec1 from " & STRCLIENT_CODE & ".dbo.Luminx1 where " & STRCLIENT_CODE & ".dbo.Luminx1.PPO = 'PHC' "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.[ASI_PTType]" & _
          "from PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE " & _
          "where PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.[ASI_Spec] = '" & GOVTIN(0) & "' " & _
          "and (PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.ClientCode = '165') "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'20131018
'          "and (PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.ClientCode = '165' and PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.PPOCode = 'PHC') "

'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "update " & STRCLIENT_CODE & ".dbo.Luminx1 set " & STRCLIENT_CODE & ".dbo.Luminx1.[PTE_Type] = '" & GOV_Values(0) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.Luminx1.PPO = 'PHC' and " & _
          "" & STRCLIENT_CODE & ".dbo.Luminx1.[spec1] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.Luminx1.[PTE_Type] is null or " & STRCLIENT_CODE & ".dbo.Luminx1.[PTE_Type] = '')"
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend

End If
'End If

End Function
Function External_NCAS_PTTYPE_Xref()
'20130520
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

If UCase(STRCLIENT_CODE) = "NCAS142" Then
If npConn.State = adStateOpen Then npConn.Close
Call Grandslam_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select spec_code from " & STRCLIENT_CODE & ".dbo.Outbound_EDI_Providers "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.[ASI_PTType]" & _
          "from PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE " & _
          "where PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.[ASI_Spec] = '" & GOVTIN(0) & "' " & _
          "and (PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.ClientCode = '142') "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'20131018 - orig:
'          "and (PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.ClientCode = '165' and PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.PPOCode = 'CAP') "

'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "update " & STRCLIENT_CODE & ".dbo.outbound_edi_providers set " & STRCLIENT_CODE & ".dbo.outbound_edi_providers.[LMX_PTE_Type] = '" & GOV_Values(0) & "' " & _
          "where " & _
          "" & STRCLIENT_CODE & ".dbo.outbound_edi_providers.[spec_code] = '" & GOVTIN(0) & "' "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend

End If
'End If

End Function
Function Grandslam_Table_ACS158_PTTYPE()
'20131004
'20130520
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

If UCase(STRCLIENT_CODE) = "ACS158" Then
If npConn.State = adStateOpen Then npConn.Close
Call Grandslam_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select spec_code from " & STRCLIENT_CODE & ".dbo.Outbound_EDI_Providers "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

'20131007 - we were looking at "ECI_To_ALX_Spec_PTType" instead of "TABLE_ECI_To_ALX_Spec_PTType"
While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select ppoprg.dbo.Table_ECI_To_ALX_Spec_PTType.[ASI_PTTYPE] " & _
          "from ppoprg.dbo.Table_ECI_To_ALX_Spec_PTType " & _
          "where ppoprg.dbo.Table_ECI_To_ALX_Spec_PTType.ASI_Spec = '" & GOVTIN(0) & "' " & _
          "and ppoprg.dbo.Table_ECI_To_ALX_Spec_PTType.ClientCode = '158' "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

'20150205 - '20141211 - not going to do it when we already have our PT_Type.
'mainQry = "update " & STRCLIENT_CODE & ".dbo.outbound_edi_providers set " & STRCLIENT_CODE & ".dbo.outbound_edi_providers.[LMX_PTE_TYPE] = '" & GOV_Values(0) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.outbound_edi_providers.spec_code = '" & GOVTIN(0) & "' "
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
mainQry = "update " & STRCLIENT_CODE & ".dbo.outbound_edi_providers set " & STRCLIENT_CODE & ".dbo.outbound_edi_providers.[LMX_PTE_TYPE] = '" & GOV_Values(0) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.outbound_edi_providers.spec_code = '" & GOVTIN(0) & "' " & _
          "and (" & STRCLIENT_CODE & ".dbo.outbound_edi_providers.[LMX_PTE_TYPE] is null or " & _
          "ltrim(rtrim(" & STRCLIENT_CODE & ".dbo.outbound_edi_providers.[LMX_PTE_TYPE])) = '') "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'end 20150205
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend

End If

End Function
Function Update_Grandslam_Table_Specialty()
'20130520
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

If UCase(STRCLIENT_CODE) = "MBA165" Then
If npConn.State = adStateOpen Then npConn.Close
Call Grandslam_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
'mainQry = "select spec1 from " & STRCLIENT_CODE & ".dbo.Luminx1 where " & STRCLIENT_CODE & ".dbo.Luminx1.PPO = 'PHC' "
mainQry = "select Spec_Client, Spec_PPO_Code, Spec_PPO_Spec, " & _
        "Spec_Convert_Spec, Spec_OCN_Matrix, Spec_Creation_Date, Spec_Misc1, Spec_OLD_Convert_Spec, " & _
        "Spec_OLD_Creation_Date, [PRV_Off/Hos], Spec_Provider_Type " & _
        "from " & STRCLIENT_CODE & ".[dbo].[Temp_Spec_Xref] "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
'If GOV_Values.State = adStateOpen Then GOV_Values.Close

'we need to make sure the PPOs get added into the table correctly, so....
If GOVTIN(1) = "BS" Then
    GOVTIN(1) = "CAP"
ElseIf GOVTIN(1) = "MUL1" Then
    GOVTIN(1) = "MUL"
ElseIf GOVTIN(1) = "IPN" Then
    GOVTIN(1) = "IDP"
ElseIf GOVTIN(1) = "CD" Then
    GOVTIN(1) = "CONN"
End If


    strQuery = "INSERT INTO PPOPRG.dbo.table_specialty (Spec_Client, Spec_PPO_Code, Spec_PPO_Spec, " & _
        "Spec_Convert_Spec, Spec_OCN_Matrix, Spec_Creation_Date, Spec_Misc1, Spec_OLD_Convert_Spec, " & _
        "Spec_OLD_Creation_Date, [PRV_Off/Hos], Spec_Provider_Type) " & _
        "select '" & GOVTIN(0) & "', '" & GOVTIN(1) & "', '" & GOVTIN(2) & "', " & _
        "'" & GOVTIN(3) & "', '" & GOVTIN(4) & "', '" & GOVTIN(5) & "', '" & GOVTIN(6) & "', '" & GOVTIN(7) & "', " & _
        "'" & GOVTIN(8) & "','" & GOVTIN(9) & "', '" & GOVTIN(10) & "' "
    'x = ExecuteSQL2(strQuery, spErr, sqlRow)
    npConn.Execute (strQuery)
'Stop
''20130320 - we only want the left 15 chars
'mainQry = "select PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.[ASI_PTType]" & _
'          "from PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE " & _
'          "where PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.[ASI_Spec] = '" & GOVTIN(0) & "' " & _
'          "and (PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.ClientCode = '165') "
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
''20131018
''          "and (PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.ClientCode = '165' and PPOPRG.dbo.Table_ECI_to_ALX_Spec_PTTYPE.PPOCode = 'PHC') "
'
''GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
'If Not GOV_Values.EOF Then
'
'mainQry = "update " & STRCLIENT_CODE & ".dbo.Luminx1 set " & STRCLIENT_CODE & ".dbo.Luminx1.[PTE_Type] = '" & GOV_Values(0) & "' " & _
'          "where " & STRCLIENT_CODE & ".dbo.Luminx1.PPO = 'PHC' and " & _
'          "" & STRCLIENT_CODE & ".dbo.Luminx1.[spec1] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.Luminx1.[PTE_Type] is null or " & STRCLIENT_CODE & ".dbo.Luminx1.[PTE_Type] = '')"
'x = ExecuteSQL2(mainQry, spErr, sqlRow)
''this updates license state and license number in lux1 with valuese from GOV_Values where its blank
'
'End If

GOVTIN.MoveNext
Wend

End If
'End If

End Function
'Function frmMain_step_11_specs_done()
Function Populate_Specs_on_import()
'20130520
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

'20160902 - if client is paragon, we need to update the NPI column with 82_NPI if there is a name, and 85_NPI if there is no name.
'20170227 / 20161227 - added BAC to this as well.
''20170316 - Adding PERFORMANCEHEALTH to this as well
'20170725 - adding ALLEGEANT to this as well
'If UCase(STRCLIENT_CODE) = "PARAGON" Or UCase(STRCLIENT_CODE) = "BAC" Or UCase(STRCLIENT_CODE) = "PERFORMANCEHEALTH" Then
'20171018 - adding IBA182_VBA to this as well
If UCase(STRCLIENT_CODE) = "PARAGON" Or UCase(STRCLIENT_CODE) = "BAC" Or UCase(STRCLIENT_CODE) = "PERFORMANCEHEALTH" Or UCase(STRCLIENT_CODE) = "ALLEGEANT" Or UCase(STRCLIENT_CODE) = "IBA182_VBA" Then

'If UCase(STRCLIENT_CODE) = "PARAGON" Then
mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
          "SET NPI =" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[82_NPI] " & _
          "where len(ltrim(rtrim([82_last_org]))) > 1 "
        x = ExecuteSQL2(mainQry, spErr, sqlRow)
mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
          "SET NPI =" & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.[85_NPI] " & _
          "where len(ltrim(rtrim([82_last_org]))) = 0 "
        x = ExecuteSQL2(mainQry, spErr, sqlRow)
End If
'20160902 - end if paragon.

'20130813 - start
'clearing out where we dont have a match


        mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.spec_code = '' where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.spec_code not in (Select spec_inbound_spec FROM " & _
            "surehit.dbo.Specialty_code where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.Spec_Code = surehit.dbo.Specialty_code.Spec_Inbound_Spec " & _
            "and surehit.dbo.Specialty_code.spec_client_code = '" & STRCLIENT_CODE & "' ) "
        x = ExecuteSQL2(mainQry, spErr, sqlRow)
        'start - blank where we xref to blank or null
                
'20220616 - we need to take "flgWLTPTEType" into consideration here, we dont want to blank our taxonomy code just b/c we dont have a spec
'we know Ogden will likely not have specs, but they do have types, and we would want those to take priority if it comes in on the claim.
If flgWLTPTEType = "Y" Then
        SQL = "UPDATE a SET a.Spec_Code = b.Spec_Outbound_Spec " & _
              "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers a " & _
                    "INNER JOIN Specialty_code b " & _
                    "ON a.Spec_Code = b.Spec_Inbound_Spec " & _
                    "AND a.client_code = b.spec_client_code " & _
                    "WHERE (b.Spec_Outbound_Spec is null or len(rtrim(ltrim(b.Spec_Outbound_Spec))) = 0 ) " & _
                    "and (b.Spec_Provider_Type is null or len(rtrim(ltrim(b.Spec_Provider_Type))) = 0 ) "
        x = ExecuteSQL2(SQL, spErr, sqlRow)
Else
        SQL = "UPDATE a SET a.Spec_Code = b.Spec_Outbound_Spec " & _
              "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers a " & _
                    "INNER JOIN Specialty_code b " & _
                    "ON a.Spec_Code = b.Spec_Inbound_Spec " & _
                    "AND a.client_code = b.spec_client_code " & _
                    "WHERE b.Spec_Outbound_Spec is null or len(rtrim(ltrim(b.Spec_Outbound_Spec))) = 0 "
        x = ExecuteSQL2(SQL, spErr, sqlRow)
End If
'20220616 - end if

        'end
'20130813 - end

'20181212
'20181108 - we want to fulfill all, but resort back to inbound claim if unable to fulfill
'Stop
If UCase(flgGOVSpecElseRollback837) = "Y" Then

    '20181114 - for BPA, they still want to do the fulfillment off the 82, so, lets put the 82 NPI in there where we have an 82 npi
    If UCase(STRCLIENT_CODE) = "BPA019" Then
        SQL = "Update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set NPI = [82_NPI] " & _
        "where [82_NPI] <> '' and [82_NPI] is not null "
        x = ExecuteSQL2(SQL, spErr, sqlRow)
    End If
    '20181114 - end
    
    mainQry = "drop table " & STRCLIENT_CODE & ".dbo.Temp_Inbound_837_Spec "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    If spErr Like "*because it does not exist*" Then
                    spErr = ""
    End If
    
'create a temp table
mainQry = "CREATE TABLE " & STRCLIENT_CODE & ".[dbo].[Temp_Inbound_837_Spec]( " & _
        "[BLI_KEY] [nvarchar](50) NOT NULL, " & _
        "[Inbound_Spec] [nvarchar](50) NOT NULL, " & _
        "[Outbound_Spec] [nvarchar](50) NOT NULL, " & _
        " ) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

mainQry = "insert into " & STRCLIENT_CODE & ".[dbo].[Temp_Inbound_837_Spec] ( " & _
        "BLI_Key, Inbound_Spec, outbound_spec ) " & _
        "select pos, spec_code, '' " & _
        "from " & STRCLIENT_CODE & ".[dbo].inbound_edi_providers "
x = ExecuteSQL2(mainQry, spErr, sqlRow)

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers " & _
        "set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.spec_code = ''  " & _
        " " & _
        " "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'Stop
End If
'flag driven

'20181108 - end
'20181212
If UCase(STRCLIENT_CODE) <> "BENESYS" Then
If npConn.State = adStateOpen Then npConn.Close
Call GOVNPI_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
'20210910 - we want CCM to use the 82 NPI for the spec stuff, but the Billing NPI gets exported.
'we will make an if statement
'20210916 - adding ShastaAdmin to this also
If UCase(STRCLIENT_CODE) = "CCM070" Or UCase(STRCLIENT_CODE) = "SHASTAADMIN" Then
mainQry = "select [82_NPI] from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers "
Else
mainQry = "select NPI from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers "
End If
'20210910 - end if
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close

'20170929 - we want to make it flag driven if we will do degree fulfillment
If flgDegreeFulfillment = "Y" Then
mainQry = "select Gov_NPI.dbo.Government_NPI.[spec_code_1], Gov_NPI.dbo.Government_NPI.[PRV_Mailing_Phone], Gov_NPI.dbo.Government_NPI.[PRV_Mailing_Fax], Gov_NPI.dbo.Government_NPI.[PRV_Credential] " & _
          "from gov_npi.dbo.government_npi " & _
          "where gov_npi.dbo.government_npi.npi = '" & GOVTIN(0) & "' "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
Else
'20140910 - we want the phone and fax from GOV_NPI if not provided.
mainQry = "select Gov_NPI.dbo.Government_NPI.[spec_code_1], Gov_NPI.dbo.Government_NPI.[PRV_Mailing_Phone], Gov_NPI.dbo.Government_NPI.[PRV_Mailing_Fax] " & _
          "from gov_npi.dbo.government_npi " & _
          "where gov_npi.dbo.government_npi.npi = '" & GOVTIN(0) & "' "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'20140910 - end
End If

'20130320 - we only want the left 15 chars
'mainQry = "select Gov_NPI.dbo.Government_NPI.[spec_code_1] " & _
'          "from gov_npi.dbo.government_npi " & _
'          "where gov_npi.dbo.government_npi.npi = '" & GOVTIN(0) & "' "
'GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

    '20210910 - we want CCM to use the 82 NPI for the spec stuff, but the Billing NPI gets exported.
    'we will make an if statement
    '20210917 - adding ShastaAdmin to this too.
    If UCase(STRCLIENT_CODE) = "CCM070" Or UCase(STRCLIENT_CODE) = "SHASTAADMIN" Then
        mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[82_NPI] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
        x = ExecuteSQL2(mainQry, spErr, sqlRow)
    'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

        '20140917 - only going to get it if it's 10 digits
        mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[Tel_Number] = '" & GOV_Values(1) & "' " & _
          "where len('" & GOV_Values(1) & "') = '10' and " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[82_NPI] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[Tel_Number] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[Tel_Number] is null or len(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[Tel_Number]) <> '10') "
        x = ExecuteSQL2(mainQry, spErr, sqlRow)

        mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[Fax_Number] = '" & GOV_Values(2) & "' " & _
          "where len('" & GOV_Values(2) & "') = '10' and " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[82_NPI] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[Fax_Number] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[Fax_Number] is null or len(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[Fax_Number]) <> '10') "
        x = ExecuteSQL2(mainQry, spErr, sqlRow)

        If flgDegreeFulfillment = "Y" Then
        '20171004
        mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[PRV_Degree] = '" & Trim(Replace(Left(GetName_forNames(GOV_Values(3)), 10), "'", "")) & "' " & _
          "where (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[PRV_Degree] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[PRV_Degree] is null) and " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[82_NPI] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[82_first] is not null and len(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[82_first]) > '0') "
        x = ExecuteSQL2(mainQry, spErr, sqlRow)

        End If
    Else
        mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '" & GOV_Values(0) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[NPI] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[spec_code] is null) "
        x = ExecuteSQL2(mainQry, spErr, sqlRow)
        'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

        '20140917 - only going to get it if it's 10 digits
        mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[Tel_Number] = '" & GOV_Values(1) & "' " & _
          "where len('" & GOV_Values(1) & "') = '10' and " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[NPI] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[Tel_Number] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[Tel_Number] is null or len(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[Tel_Number]) <> '10') "
        x = ExecuteSQL2(mainQry, spErr, sqlRow)

        mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[Fax_Number] = '" & GOV_Values(2) & "' " & _
          "where len('" & GOV_Values(2) & "') = '10' and " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[NPI] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[Fax_Number] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[Fax_Number] is null or len(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[Fax_Number]) <> '10') "
        x = ExecuteSQL2(mainQry, spErr, sqlRow)

        If flgDegreeFulfillment = "Y" Then
        '20171004
        mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[PRV_Degree] = '" & Trim(Replace(Left(GetName_forNames(GOV_Values(3)), 10), "'", "")) & "' " & _
          "where (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[PRV_Degree] = '' or " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[PRV_Degree] is null) and " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[NPI] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[82_first] is not null and len(" & STRCLIENT_CODE & ".dbo.inbound_edi_providers.[82_first]) > '0') "
        x = ExecuteSQL2(mainQry, spErr, sqlRow)
        End If
    End If
    '20210910 - end if for CCM
End If

GOVTIN.MoveNext
Wend

End If
'End If
'20130520 end

'20181212
'20181108 - more flgGOVSpecElseRollback837 logic
If UCase(flgGOVSpecElseRollback837) = "Y" Then

'lets blank where our x-ref is junk
'20130813 - start
'clearing out where we dont have a match
        mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.spec_code = '' where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.spec_code not in (Select spec_inbound_spec FROM " & _
            "surehit.dbo.Specialty_code where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.Spec_Code = surehit.dbo.Specialty_code.Spec_Inbound_Spec " & _
            "and surehit.dbo.Specialty_code.spec_client_code = '" & STRCLIENT_CODE & "' ) "
        x = ExecuteSQL2(mainQry, spErr, sqlRow)

        'start - blank where we xref to blank or null
        SQL = "UPDATE a SET a.Spec_Code = b.Spec_Outbound_Spec " & _
              "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers a " & _
                    "INNER JOIN Specialty_code b " & _
                    "ON a.Spec_Code = b.Spec_Inbound_Spec " & _
                    "AND a.client_code = b.spec_client_code " & _
                    "where b.Spec_Outbound_Spec is null or len(rtrim(ltrim(b.Spec_Outbound_Spec))) = 0 "
        x = ExecuteSQL2(SQL, spErr, sqlRow)
        'end
        
'so now we need to update our spec with what was in 837 where it is blank in inbound_edi_providers
        SQL = "UPDATE a SET a.Spec_Code = b.Inbound_Spec " & _
              "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers a " & _
                    "INNER JOIN " & STRCLIENT_CODE & ".dbo.Temp_Inbound_837_Spec b " & _
                    "ON a.pos = b.bli_key " & _
                    " " & _
                    "WHERE len(ltrim(rtrim(b.inbound_spec))) > 0 and " & _
                    "len(ltrim(rtrim(a.spec_code))) = 0 "
        x = ExecuteSQL2(SQL, spErr, sqlRow)
        'end

'end adding it back
'20130813 - end

    '20181114 - if BPA, lets put the 85_NPI back in the NPI field, period.
    If UCase(STRCLIENT_CODE) = "BPA019" Then
        SQL = "Update " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers set NPI = [85_NPI] "

        '"where [85_NPI] <> '' and [85_NPI] is not null "
        x = ExecuteSQL2(SQL, spErr, sqlRow)
    End If
    '20181114 - end
    
End If
'20181108 - end flgGOVSpecElseRollback837 logic
'20181212 - end
'20130520 - we should be good with the query above now, hitting the correct table, the one
'that is updated monthly.  4+ million recs.

'        '20130215 - we are now hitting the NPI_Taxonomy table to populate Spec Codes based on the NPI_Taxonomy codes
'        SQL = "update a set a.[spec_code] = b.[CodeValue] " & _
'              "from " & STRCLIENT_CODE & ".dbo.inbound_edi_providers a " & _
'              "INNER JOIN surehit.dbo.NPI_Taxonomy b ON a.[NPI] = b.[NPI] " & _
'              "where (a.[spec_code] is null or LEN(a.[spec_code]) = '0')"
'        x = ExecuteSQL2(SQL, spErr, sqlRow)
        'end 20130104
        
'20160902 - lets blank it back out like it was before this function.
'20170227 / 20161227 - added BAC to this as well.
''20170316 - Adding PERFORMANCEHEALTH to this as well
'20170725 - adding ALLEGEANT to this as well
'If UCase(STRCLIENT_CODE) = "PARAGON" Or UCase(STRCLIENT_CODE) = "BAC" Or UCase(STRCLIENT_CODE) = "PERFORMANCEHEALTH" Then
'20171018 - adding IBA182_VBA to this as well
If UCase(STRCLIENT_CODE) = "PARAGON" Or UCase(STRCLIENT_CODE) = "BAC" Or UCase(STRCLIENT_CODE) = "PERFORMANCEHEALTH" Or UCase(STRCLIENT_CODE) = "ALLEGEANT" Or UCase(STRCLIENT_CODE) = "IBA182_VBA" Then

'If UCase(STRCLIENT_CODE) = "PARAGON" Then
mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
          "SET NPI = '' "
        x = ExecuteSQL2(mainQry, spErr, sqlRow)
End If

End Function
'Function frmMain_step_11_specs_done()
Sub frmMain_step_11_specs_done()

'20130520
'We are setting this on inbound now, so we shouldnt have to do it again.  If so, just
'copy the logic from above, change inbound to outbound, and carry on.

        '20130104 - we are now hitting the NPI_Taxonomy table to populate Spec Codes based on the NPI_Taxonomy codes
'        SQL = "update a set a.[spec_code] = b.[CodeValue] " & _
'              "from " & STRCLIENT_CODE & ".dbo.outbound_edi_providers a " & _
'              "INNER JOIN surehit.dbo.NPI_Taxonomy b ON a.[NPI] = b.[NPI] " & _
'              "where (a.[spec_code] is null or LEN(a.[spec_code]) = '0')"
'        x = ExecuteSQL2(SQL, spErr, sqlRow)
        'end 20130104


'20220729 - commenting out from Advantek program
'20150605 - advantek logic
'20160914 - Raquel sent email to Genine and Dave does not want this logic applied.
'    If UCase(STRCLIENT_CODE) = "ADVANTEK" Then
'        SQL = "Update " & STRCLIENT_CODE & ".dbo.Outbound_EDI_Providers " & _
'                "Set " & STRCLIENT_CODE & ".dbo.Outbound_EDI_Providers.Spec_Code = 'VN', " & STRCLIENT_CODE & ".dbo.Outbound_EDI_Providers.LMX_PTE_Type = 'VN' " & _
'                "WHERE " & STRCLIENT_CODE & ".dbo.Outbound_EDI_Providers.Sub_Type = '11' " & _
'                "and len(rtrim(ltrim([82_last_org]))) = 0"
'                 x = ExecuteSQL2(SQL, spErr, sqlRow)
'    End If
        'thats all we need to do since we are handling the rest in change_luminx_default
'20150605 - end
'20220729 - end commenting out

        mainQry = "select count(*) from (Select distinct spec_code, client_code FROM " & STRCLIENT_CODE & ".dbo.Outbound_EDI_Providers " & _
            "left JOIN surehit.dbo.Specialty_code ON Spec_Code = Spec_Inbound_Spec " & _
            "AND client_code = spec_client_code where spec_client_code is null) a " & _
            "where len(a.Spec_Code) > 2"
            '20131018 - where where len(a.Spec_Code)<>0 changed to > 2

        x = ExecuteSQL(mainQry, rscol, rsmodal)

        'this is for prairie, we don't need it in here.
        ' GS - 10/2/2007 ADD LOGIC FOR PSE006 FOR PPO ppi AND SAG
        'mainQry = SQL = "UPDATE Outbound_EDI_Providers SET spec_code = NULL WHERE client_code = 'PSE006' and ppo_code = 'SAG' or client_code = 'PSE006' and ppo_code = 'PPI'"
        'x = ExecuteSQL(mainQry, rscol, rsmodal)
        ' gs - 10/2/2007 - end add

        If Trim(rscol(0, 0)) = 0 Then

                    '20121128 - for VBA - they have Provider_types
            If flgClient_Export_Format = "VBA" Then
                SQL = "Update " & STRCLIENT_CODE & ".dbo.Outbound_EDI_Providers Set " & STRCLIENT_CODE & ".dbo.Outbound_EDI_Providers.not_xref_ppo = '' "
                x = ExecuteSQL2(SQL, spErr, sqlRow)

                SQL = "Update a Set a.Spec_Code = b.Spec_Outbound_Spec, a.not_xref_ppo = b.spec_provider_type " & _
                "FROM " & STRCLIENT_CODE & ".dbo.Outbound_EDI_Providers a " & _
                "INNER JOIN surehit.dbo.Specialty_code b ON a.Spec_Code = b.Spec_Inbound_Spec " & _
                "AND a.client_code = b.spec_client_code " & _
                "WHERE a.Release_Flag Not LIKE '%Not_Rel%' or a.Release_Flag is null "
                 x = ExecuteSQL2(SQL, spErr, sqlRow)
            Else

            Call UpdateSpec
            'need error
            'If Len(spErr) > 0 Then GoTo SP_SQL_Error
            End If

            x = Step_Complete(11, "Spec Codes Updated (none unmatched)")
            x = UpdateReporter("spec='Matched'")
        Else
            Screen.MousePointer = vbDefault
            'frmUnmatched_Spec.Show 1
            'this is our regular spec x-ref table.  Should only contain taxonomy codes...
            frmSpec.Show 1
            If flgAbort <> "N" Then GoTo Aborted
            Screen.MousePointer = vbHourglass

            '20121128 - for VBA - they have Provider_types
            If flgClient_Export_Format = "VBA" Then
                SQL = "Update " & STRCLIENT_CODE & ".dbo.Outbound_EDI_Providers Set " & STRCLIENT_CODE & ".dbo.Outbound_EDI_Providers.not_xref_ppo = '' "
                x = ExecuteSQL2(SQL, spErr, sqlRow)

                SQL = "Update a Set a.Spec_Code = b.Spec_Outbound_Spec, a.not_xref_ppo = b.spec_provider_type " & _
                "FROM " & STRCLIENT_CODE & ".dbo.Outbound_EDI_Providers a " & _
                "INNER JOIN surehit.dbo.Specialty_code b ON a.Spec_Code = b.Spec_Inbound_Spec " & _
                "AND a.client_code = b.spec_client_code " & _
                "WHERE a.Release_Flag Not LIKE '%Not_Rel%' or a.Release_Flag is null "
                 x = ExecuteSQL2(SQL, spErr, sqlRow)
            Else
            Call UpdateSpec
            'need error
            'If Len(spErr) > 0 Then GoTo SP_SQL_Error
            End If
            x = Step_Complete(11, "Spec Codes Updated (" & cntSpec & " Specs inserted)")
            x = UpdateReporter("spec='" & cntSpec & " added'")
        End If
        DoEvents
        Screen.MousePointer = vbDefault
        'x = ShortDelay()
        Screen.MousePointer = vbHourglass

'20140905 - copied from ACS prog
'20121114
If UCase(STRCLIENT_CODE) = "ACS158" And Left(Right(GS_8, 5), 3) = "224" Then
    mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.outbound_edi_providers SET LMX_PTE_Type = 'DS', Spec_Code = 'GT' " & _
        "WHERE LMX_PTE_Type <> 'DS' OR LMX_PTE_Type is null "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
End If
'20121114 - end

'20130423 - create the fee sched off the inbound code of the spec x-ref
If UCase(STRCLIENT_CODE) = "ACS158" Then
    'mainQry = "UPDATE o SET o.sched =  cast(o.UPIN_Number as varchar) + cast(a.spec_code_in as varchar) "
    mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.outbound_edi_providers SET sched =  cast(UPIN_Number as varchar) + cast(spec_code as varchar) " & _
    "From " & STRCLIENT_CODE & ".dbo.outbound_edi_providers o JOIN " & STRCLIENT_CODE & ".dbo.ACS158_Spec_Xref a ON " & _
    "o.Spec_Code = a.spec_code_out WHERE o.ppo_code = a.ppo_code and len(UPIN_Number) = 4 "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
End If
'20130423 - end

If UCase(STRCLIENT_CODE) = "ACS158" Then
    mainQry = "UPDATE " & STRCLIENT_CODE & ".dbo.outbound_edi_providers SET sched = UPIN_Number where sched is null "
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
End If
'20140905 - end

'20131101 - from NCAS
If UCase(flgClient_Export_Format) = "LUMINX" And UCase(STRCLIENT_CODE) = "NCAS142" Then
        '20110408 - djs - this is where we will set Outbound_Edi_Providers.Spec_match_Step = 1
        SQL = "update " & STRCLIENT_CODE & ".dbo.outbound_edi_providers set spec_match_step = '1' where [spec_code] is not null and LMX_PTE_Type is not null "
        x = ExecuteSQL2(SQL, spErr, sqlRow)

    '20190915 - special query for danny
        SQL = "update b set b.[LastHit] = getdate() from " & STRCLIENT_CODE & ".dbo.outbound_edi_providers a INNER JOIN surehit.dbo.NPI_Taxonomy b ON a.[NPI] = b.[NPI] where (a.[spec_code] is null or LEN(a.[spec_code]) = '0')"
        x = ExecuteSQL2(SQL, spErr, sqlRow)
    '20190915 - end special query for danny
    
        'dont think we need this....
        SQL = "update a set a.[spec_code] = b.[CodeValue] from " & STRCLIENT_CODE & ".dbo.outbound_edi_providers a INNER JOIN surehit.dbo.NPI_Taxonomy b ON a.[NPI] = b.[NPI] where (a.[spec_code] is null or LEN(a.[spec_code]) = '0')"
        x = ExecuteSQL2(SQL, spErr, sqlRow)
        Call UpdateSpec
        If Len(spErr) > 0 Then Stop

        '20131118 - ncas, we dont want the pte types populated unless from x-ref table.
        SQL = "update " & STRCLIENT_CODE & ".dbo.outbound_edi_providers set [LMX_PTE_Type] = '' "
        x = ExecuteSQL2(SQL, spErr, sqlRow)
        '20131118 - end

        SQL = "update " & STRCLIENT_CODE & ".dbo.outbound_edi_providers set spec_match_step = 'N' where ([spec_code] is not null or LEN([spec_code]) <> '0') and (LMX_PTE_Type is not null and LEN([LMX_PTE_Type]) <> '0') and (spec_match_step is null or LEN([LMX_PTE_Type]) = '0')"
        x = ExecuteSQL2(SQL, spErr, sqlRow)
        'end 20111207 - djs - new step 2 logic - NPI_Taxonomy table

        'DJS - 20101222 - this is where we do Spec Update 2 of 5
        'we are working in outbound_EDI_providers
        'step (1 of 5 was on import where we bring in spec code from REF*BI or REF*PE)
        'note: that does not do PTE_Type
        'was this, but slow, updated to join
        'SQL = "update a set a.[spec_code] = b.[spec_code], a.[LMX_PTE_Type] = b.[Spec_Type] from surehit.dbo.outbound_edi_providers a, NCAS142.dbo.NCAS_Spec_Codes b where a.[spec_code] is null or LEN(a.[spec_code]) = 0 and a.[BLI_ID] = b.[bli_id] and (a.[LMX_PTE_Type] is null or LEN(a.[LMX_PTE_Type]) = 0)"

'20131119 - commenting this out
'        SQL = "update a set a.[spec_code] = b.[spec_code], a.[LMX_PTE_Type] = b.[Spec_Type] from " & STRCLIENT_CODE & ".dbo.outbound_edi_providers a INNER JOIN " & STRCLIENT_CODE & ".dbo.NCAS_Spec_Codes b ON a.[BLI_ID] = b.[bli_id] where (a.[spec_code] is null or LEN(a.[spec_code]) = '0') and (a.[LMX_PTE_Type] is null or LEN(a.[LMX_PTE_Type]) = '0')"
'        x = ExecuteSQL2(SQL, spErr, sqlRow)
'
'        'end DJS - 20101222 - step 2 of 5
'
'        '20110408 - djs - this is where we will set Outbound_Edi_Providers.Spec_match_Step = 2
'        SQL = "update " & STRCLIENT_CODE & ".dbo.outbound_edi_providers set spec_match_step = '2' where [spec_code] is not null and LMX_PTE_Type is not null and spec_match_step is null "
'        x = ExecuteSQL2(SQL, spErr, sqlRow)
'        'end - 20110408
'20131119 - done commenting this out

        'DJS - 20101222 - this is where we do Spec Update 3 of 5
        'we are working in outbound_EDI_providers

        SQL = "update a set a.[spec_code] = b.[outbound_spec], a.[LMX_PTE_Type] = b.[Outbound_PTE_Type] from " & STRCLIENT_CODE & ".dbo.Outbound_edi_providers a, ncas142.dbo.facility_spec_keyword b where (a.[spec_code] is null or LEN(a.[spec_code]) = 0) and (a.[85_last_org] like '%' + b.[inbound_facility_keyword] + '%') "
        x = ExecuteSQL2(SQL, spErr, sqlRow)
        'end DJS - 20101222 - step 3 of 5

'20110705 - DJS - we can't have spec/pte of H where we have a first/last name populated (per Peggy)
        SQL = "update a set a.[spec_code] = '', a.[LMX_PTE_Type] = '' from " & STRCLIENT_CODE & ".dbo.Outbound_edi_providers a where (LEN(a.[82_first]) > 0 and a.[spec_code] = 'H' and a.[LMX_PTE_Type] = 'H') "
        x = ExecuteSQL2(SQL, spErr, sqlRow)


        '20110408 - djs - this is where we will set Outbound_Edi_Providers.Spec_match_Step = 3
        SQL = "update " & STRCLIENT_CODE & ".dbo.outbound_edi_providers set spec_match_step = '3' where [spec_code] is not null and LMX_PTE_Type is not null and spec_match_step is null "
        x = ExecuteSQL2(SQL, spErr, sqlRow)
        'end - 20110408

        'DJS - 20101222 - this is where we do Spec Update 4 of 5
        'we are working in outbound_EDI_providers

       If flgPPO_Routing <> "" Then
       SQL = "UPDATE a set a.[spec_code] = b.[Spec1], a.[LMX_PTE_Type] = b.[PTE_Type] from  " & STRCLIENT_CODE & ".dbo.outbound_edi_providers a INNER JOIN " & STRCLIENT_CODE & ".dbo." & flgPPO_Routing & " b ON a.[85_SSN_TIN] = b.[Tax_id] where (a.[spec_code] is null or LEN(a.[spec_code]) = '0') and (a.[LMX_PTE_Type] is null or LEN(a.[LMX_PTE_Type]) = '0')"
       x = ExecuteSQL2(SQL, spErr, sqlRow)
       End If
        'end DJS - 20101222 - step 4 of 5

'20110705 - DJS - we can't have spec/pte of H where we have a first/last name populated (per Peggy)
        SQL = "update a set a.[spec_code] = '', a.[LMX_PTE_Type] = '' from " & STRCLIENT_CODE & ".dbo.Outbound_edi_providers a where (LEN(a.[82_first]) > 0 and a.[spec_code] = 'H' and a.[LMX_PTE_Type] = 'H') "
        x = ExecuteSQL2(SQL, spErr, sqlRow)

        '20110408 - djs - this is where we will set Outbound_Edi_Providers.Spec_match_Step = 4
        SQL = "update " & STRCLIENT_CODE & ".dbo.outbound_edi_providers set spec_match_step = '4' where [spec_code] is not null and LMX_PTE_Type is not null and spec_match_step is null "
        x = ExecuteSQL2(SQL, spErr, sqlRow)
        'end - 20110408

'20131114 - assign the PTE Types from Granslam
Call External_NCAS_PTTYPE_Xref
'20131114 - end


'20110707 - DJS - we can't have spec/pte of H in a Prof file (per Peggy)
 'If Right(GS_8, 4) = "98A1" Or Right(GS_8, 5) = "222A1" Then
 If GS_8_value = "098" Or GS_8_value = "222" Then
        SQL = "update a set a.[spec_code] = '', a.[LMX_PTE_Type] = '' from " & STRCLIENT_CODE & ".dbo.Outbound_edi_providers a where (a.[spec_code] = 'H' and a.[LMX_PTE_Type] = 'H') "
        x = ExecuteSQL2(SQL, spErr, sqlRow)
 End If
        'end - 20110408
End If

'end 20131101

Exit Sub
'is this right here?
Aborted:
    Screen.MousePointer = vbDefault
    mainQry = "if exists (select * from tempdb..sysobjects where name = '##ReProcess') drop table ##ReProcess"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    'need error
    'If Len(spErr) > 0 Then GoTo SP_SQL_Error

    If flgAbort = "S" Then
        MsgBox ("File " & inputFile & " is being skipped.  It should be backed out and run again later.")
        flgAbort = "N"
        SQL = "TRUNCATE TABLE Chekka"
        x = ExecuteSQL2(SQL, spErr, sqlRow)
        'need error
        'GoTo WriteToClaims_Error
    Else
        If flgAbort = "E" Then
            MsgBox ("Program is ending.  Current file should be backed out.")
            Exit Sub
        End If
    End If


End Sub
Sub Populate_Specs_From_External()

'clearing out where we dont have a match
'20220615 - going to hold this for WLT b/c of possible type export
'If flgClient_Export_Format <> "WLT" Then
If flgWLTPTEType <> "Y" Then
        mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_edi_providers set " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.spec_code = '' where " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers.spec_code not in (Select spec_inbound_spec FROM " & _
            "surehit.dbo.Specialty_code where " & STRCLIENT_CODE & ".dbo.inbound_edi_providers.Spec_Code = surehit.dbo.Specialty_code.Spec_Inbound_Spec " & _
            "and surehit.dbo.Specialty_code.spec_client_code = '" & STRCLIENT_CODE & "' ) "
        x = ExecuteSQL2(mainQry, spErr, sqlRow)

        'start - blank where we xref to blank or null
        SQL = "UPDATE a SET a.Spec_Code = b.Spec_Outbound_Spec " & _
              "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers a " & _
                    "INNER JOIN Specialty_code b " & _
                    "ON a.Spec_Code = b.Spec_Inbound_Spec " & _
                    "AND a.client_code = b.spec_client_code " & _
                    "WHERE b.Spec_Outbound_Spec is null or len(rtrim(ltrim(b.Spec_Outbound_Spec))) = 0 "
        x = ExecuteSQL2(SQL, spErr, sqlRow)
        'end
End If
'20220615 - end if

'20130809 - look to beech
If UCase(STRCLIENT_CODE) = "BENESYS" Then
'20140428 - we need to blank an x-ref of what we pulled in from the claim - to see if it's 011
        SQL = "UPDATE a SET a.Spec_Code = '011' " & _
              "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers a " & _
                    "INNER JOIN Specialty_code b " & _
                    "ON a.Spec_Code = b.Spec_Inbound_Spec " & _
                    "AND a.client_code = b.spec_client_code " & _
                    "WHERE b.Spec_Outbound_Spec = '011' "
        x = ExecuteSQL2(SQL, spErr, sqlRow)

        SQL = "UPDATE a SET a.Spec_Code = '037' " & _
              "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers a " & _
                    "INNER JOIN Specialty_code b " & _
                    "ON a.Spec_Code = b.Spec_Inbound_Spec " & _
                    "AND a.client_code = b.spec_client_code " & _
                    "WHERE b.Spec_Outbound_Spec = '037' "
        x = ExecuteSQL2(SQL, spErr, sqlRow)

'********************************************************
'we need this to store the '011' codes from above incase we need to move them back.
Call Save_Original_Spec_027
'20140428 - end
Call External_CAP027_Database_Specs_on_import
'Call Check_Grandslam_Unmatched_Spec
Call External_027_CAP_Spec_Xref
'20140428 - we do our normal CAP027 spec lookup
'1) now we need to go back and get the spec2 code if the spec1 code was x-ref'd as 011
Call External_CAP027_Database_Specs_on_import_2
'Check_Grandslam_Unmatched_Spec
Call External_027_CAP_Spec_Xref
'2) if the spec2 code was 011 or unknown, we will resort back to code1
'Call Save_Original_Spec_027
Call Move_Original_Spec_027

'********************************************************
Call External_MUL027_Database_Specs_on_import
Call External_027_MUL_Spec_Xref
Call External_MUL027_Database_Specs_on_import_2
Call External_027_MUL_Spec_Xref
Call Move_Original_Spec_027
'********************************************************
Call External_PHCS027_Database_Specs_on_import
Call External_027_PHCS_Spec_Xref
Call External_PHCS027_Database_Specs_on_import_2
Call External_027_PHCS_Spec_Xref
Call Move_Original_Spec_027
'********************************************************

Call External_GOVNPI_027_Database_specs_on_import

'Call External_027_MUL_Spec_Xref
End If
'20130809 - end beech

'20130809 - look to beech
If UCase(STRCLIENT_CODE) = "MBA165" Then
    If (Left(Right(GS_8, 5), 3) <> "224") And (Left(Right(GS_8, 5), 3) <> "097") Then
        Call MBA_UU_PPO
        Call Percentage_of_PPO
        Call External_CAP165_Database_Specs_on_import
        Call External_MUL165_Database_Specs_on_import
        Call External_PHCS165_Database_Specs_on_import
        Call External_IDP165_Database_Specs_on_import
        Call External_HIN165_Database_Specs_on_import
        Call External_HUT165_Database_Specs_on_import

        Call Delete_NonPar_where_Par

        Call External_165_CAP_Spec_Xref
        Call External_165_MUL_Spec_Xref
        Call External_165_PHCS_Spec_Xref
        Call External_165_IDP_Spec_Xref
        Call External_165_HIN_Spec_Xref
        Call External_165_HUT_Spec_Xref

'20131029 - this could be put into function.  Checks to see if we have any unmatched spec codes.
'this looks in the surehit specialty code table for specs with length greater than 2,
'but we add to the GrandSlam instance.
'this is where we check to see if we've pulled anything in that we dont have an x-ref for:
        mainQry = "select count(*) from (Select distinct spec_code, client_code FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
            "left JOIN surehit.dbo.Specialty_code ON Spec_Code = Spec_Inbound_Spec " & _
            "AND client_code = spec_client_code where spec_client_code is null and upper(ppo_code) <> 'NONPAR') a " & _
            "where len(a.Spec_Code) > 2"

        x = ExecuteSQL(mainQry, rscol, rsmodal)

        If Trim(rscol(0, 0)) > 0 Then
        'we show our new form
            frmUnmatched_Spec.Show 1
            'after we close our form, we run thru these spec x-refs for specs that are over length of 2.
            Call External_165_CAP_Spec_Xref_over_2
            Call External_165_MUL_Spec_Xref_over_2
            Call External_165_PHCS_Spec_Xref_over_2
            Call External_165_IDP_Spec_Xref_over_2
            Call External_165_HIN_Spec_Xref_over_2
            Call External_165_HUT_Spec_Xref_over_2
        End If
    'end the check
    '20131029 - end spec checking
    End If

    If (Left(Right(GS_8, 5), 3) = "224") Or (Left(Right(GS_8, 5), 3) = "097") Then
        Call External_CONN165_Database_Specs_on_import
        Call Delete_NonPar_where_Par
        Call External_165_Conn_Spec_Xref

'20131029 - this could be put into function.  Checks to see if we have any unmatched spec codes.
'this looks in the surehit specialty code table for specs with length greater than 2,
'but we add to the GrandSlam instance.
'this is where we check to see if we've pulled anything in that we dont have an x-ref for:
        mainQry = "select count(*) from (Select distinct spec_code, client_code FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
            "left JOIN surehit.dbo.Specialty_code ON Spec_Code = Spec_Inbound_Spec " & _
            "AND client_code = spec_client_code where spec_client_code is null and upper(ppo_code) <> 'NONPAR') a " & _
            "where len(a.Spec_Code) > 2"
        x = ExecuteSQL(mainQry, rscol, rsmodal)

        If Trim(rscol(0, 0)) > 0 Then
            frmUnmatched_Spec.Show 1
            Call External_165_Conn_Spec_Xref
        End If
    End If
End If
'20130809 - end beech

        DoEvents
        Screen.MousePointer = vbDefault
        'x = ShortDelay()
        Screen.MousePointer = vbHourglass
Exit Sub
'is this right here?
Aborted:
    Screen.MousePointer = vbDefault
    mainQry = "if exists (select * from tempdb..sysobjects where name = '##ReProcess') drop table ##ReProcess"
    x = ExecuteSQL2(mainQry, spErr, sqlRow)
    'need error
    'If Len(spErr) > 0 Then GoTo SP_SQL_Error

    If flgAbort = "S" Then
        MsgBox ("File " & inputFile & " is being skipped.  It should be backed out and run again later.")
        flgAbort = "N"
        SQL = "TRUNCATE TABLE Chekka"
        x = ExecuteSQL2(SQL, spErr, sqlRow)
        'need error
        'GoTo WriteToClaims_Error
    Else
        If flgAbort = "E" Then
            MsgBox ("Program is ending.  Current file should be backed out.")
            Exit Sub
        End If
    End If


End Sub
Function Check_Grandslam_Unmatched_Spec()

'Call Grandslam_Conn

        mainQry = "select count(*) from (Select distinct spec_code, client_code FROM " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
            "left JOIN surehit.dbo.Specialty_code ON Spec_Code = Spec_Inbound_Spec " & _
            "AND client_code = spec_client_code where spec_client_code is null and upper(ppo_code) <> 'NONPAR') a " & _
            "where len(a.Spec_Code) > 2"

        x = ExecuteSQL(mainQry, rscol, rsmodal)

        If Trim(rscol(0, 0)) > 0 Then
            frmUnmatched_Spec.Show 1
        End If
End Function

Function frmMain_step_12_done()

Dim lstInd As Integer

If writeClaimErr = "Y" Then
            x = Step_Complete(12, "Error on BLI Key Insert into Claims File. ")
            x = UpdateReporter("pop_claim_clm='ERROR'")
            frmMain.lstFileList.Text = inputFile
            lstInd = frmMain.lstFileList.ListIndex
            frmMain.lstFileList.RemoveItem (lstInd)
            frmMain.lstFileList.AddItem "ERROR - " & inputFile, lstInd
            'frmMain.lblFileList.Caption = Replace(frmMain.lblFileList.Caption, inputFile, "ERROR - " & inputFile)
            'need error here
            'GoTo WriteToClaims_Error
        Else
            x = Step_Complete(12, "BLI Key Inserted into Claims File. " & cntClaims & " Claims ( " & cntCLMgroup & _
                " grouped) and " & cntPRV & " Providers")
            x = UpdateReporter("pop_claim_clm='" & cntClaims & "',pop_claim_grp='" & cntCLMgroup & "',pop_claim_prv='" & cntPRV & "'")
        End If
        frmMain.lblExport1.Visible = True
        frmMain.lblExpFile1.Caption = destPath
        frmMain.lblExpFile1.Visible = True
        DoEvents
        Screen.MousePointer = vbDefault
        'x = ShortDelay()
        Screen.MousePointer = vbHourglass

End Function

Function frmMain_step_13_done()

Dim strTemp As String
        x = Step_Complete(13, cntOutbound & " Providers Exported." & vbCrLf & "(" & cntExternalUpdate & " fees updated)")
        x = UpdateReporter("outbound='" & cntOutbound & "', bli_errors='" & _
            cntBLIErr & "', ext_demo='" & cntExternalUpdate & " updates'")
        strTemp = "orig_file='" & fullINpath & "',unwrap_file='" & fullOUTpath & _
            "',claim_file='" & finalPRV & "\bli_" & inputFile & "',prv_file='" & _
            strFILE & "',zp4_prv_file='" & strFILE1 & "'"
        x = UpdateReporter(strTemp)
        frmMain.lblExport2.Visible = True
        frmMain.lblExpFile2.Caption = finalPRV
        frmMain.lblExpFile2.Visible = True
        DoEvents
        Screen.MousePointer = vbDefault
        'x = ShortDelay()
        DoEvents
        Screen.MousePointer = vbHourglass

End Function

Function frmMain_file_done()
Dim lstInd As Integer
'x = ShortDelay()
'DoEvents
Screen.MousePointer = vbDefault
frmMain.lstFileList.Text = inputFile
lstInd = frmMain.lstFileList.ListIndex
frmMain.lstFileList.RemoveItem (lstInd)
frmMain.lstFileList.AddItem "DONE - " & inputFile, lstInd

'frmMain.lblFileList.Caption = Replace(frmMain.lblFileList.Caption, inputFile, "DONE - " & inputFile)


End Function

Function frmMain_file_skipped()
Dim lstInd As Integer
'x = ShortDelay()
'DoEvents
Screen.MousePointer = vbDefault
frmMain.lstFileList.Text = inputFile
lstInd = frmMain.lstFileList.ListIndex
frmMain.lstFileList.RemoveItem (lstInd)
If flgAbort = "E" Then
frmMain.lstFileList.AddItem "HALTED - " & inputFile, lstInd
frmMain.lblFileList.Caption = Replace(frmMain.lblFileList.Caption, inputFile, "HALTED - " & inputFile)
Else
frmMain.lstFileList.AddItem "SKIPPED - " & inputFile, lstInd
frmMain.lblFileList.Caption = Replace(frmMain.lblFileList.Caption, inputFile, "SKIPPED - " & inputFile)
End If
'frmMain.lblFileList.Caption = Replace(frmMain.lblFileList.Caption, inputFile, "SKIPPED - " & inputFile)

End Function

Function Grandslam_Table_Specialty()
'20131004
'20130520
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

If UCase(STRCLIENT_CODE) = "ACS158" Then

'20131008 - update to MED, change it back at the end
mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set PPO_Code = 'MED' where ppo_code = '561629757' "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20131008 - end

If npConn.State = adStateOpen Then npConn.Close
Call Grandslam_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select spec_code, ppo_code from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select ppoprg.dbo.table_specialty.[spec_convert_spec] " & _
          "from ppoprg.dbo.table_specialty " & _
          "where ppoprg.dbo.table_specialty.spec_ppo_spec = '" & GOVTIN(0) & "' " & _
          "and ppoprg.dbo.table_specialty.spec_ppo_code = '" & GOVTIN(1) & "' " & _
          "and ppoprg.dbo.table_specialty.spec_client = '158' "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[spec_code] = '" & GOV_Values(0) & "', " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[office_sent] = '" & GOV_Values(0) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.spec_code = '" & GOVTIN(0) & "' and " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.ppo_code = '" & GOVTIN(1) & "'  "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend

'20131004 - update to MED, change it back at the end
mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set PPO_Code = '561629757' where ppo_code = 'MED' "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'20131004 - end

End If

End Function

Function Gov_NPI_Spec()
'20130520
Dim GOVTIN As New ADODB.Recordset
Dim GOV_Values As New ADODB.Recordset
'update surehit.dbo.luminx1 set PTELICNST = '' PTELICNBR ''
'20130327

'20131004 - we have our office_sent fields marked, skip those.
'Stop

'20130813 - start
'clearing out where we dont have a match
        mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.spec_code = '' where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.spec_code not in (Select spec_inbound_spec FROM " & _
            "surehit.dbo.Specialty_code where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.Spec_Code = .Specialty_code.Spec_Inbound_Spec " & _
            "and surehit.dbo.Specialty_code.spec_client_code = '" & STRCLIENT_CODE & "' ) AND " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.office_sent is null "
        x = ExecuteSQL2(mainQry, spErr, sqlRow)

        'start - blank where we xref to blank or null
        SQL = "UPDATE a SET a.Spec_Code = b.Spec_Outbound_Spec " & _
              "From " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers a " & _
                    "INNER JOIN Specialty_code b " & _
                    "ON a.Spec_Code = b.Spec_Inbound_Spec " & _
                    "AND a.client_code = b.spec_client_code " & _
                    "WHERE b.Spec_Outbound_Spec is null or len(rtrim(ltrim(b.Spec_Outbound_Spec))) = 0 "
        x = ExecuteSQL2(SQL, spErr, sqlRow)
        'end
'20130813 - end

If UCase(STRCLIENT_CODE) = "ACS158" Then
If npConn.State = adStateOpen Then npConn.Close
Call GOVNPI_Conn

If GOVTIN.State = adStateOpen Then GOVTIN.Close
mainQry = "select NPI from " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers " & _
          "where (" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[spec_code] is null) "
GOVTIN.Open mainQry, shConn, adOpenStatic, adLockOptimistic
'GOVTIN gives us the NPI number of the data in inbound

While Not GOVTIN.EOF
If GOV_Values.State = adStateOpen Then GOV_Values.Close
'20130320 - we only want the left 15 chars
mainQry = "select Gov_NPI.dbo.Government_NPI.[spec_code_1] " & _
          "from gov_npi.dbo.government_npi " & _
          "where gov_npi.dbo.government_npi.npi = '" & GOVTIN(0) & "' "
GOV_Values.Open mainQry, npConn, adOpenStatic, adLockOptimistic
'GOV_Values gives us the Spec_Code_1 from the gov NPI with same NPI
If Not GOV_Values.EOF Then

mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[spec_code] = '" & GOV_Values(0) & "' " & _
          "where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[NPI] = '" & GOVTIN(0) & "' and (" & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[spec_code] = '' or " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.[spec_code] is null) "
x = ExecuteSQL2(mainQry, spErr, sqlRow)
'this updates license state and license number in lux1 with valuese from GOV_Values where its blank

End If

GOVTIN.MoveNext
Wend

End If

        mainQry = "update " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers set " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.office_sent = null where " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.office_sent = " & STRCLIENT_CODE & ".dbo.inbound_EDI_Providers.spec_code  "
        x = ExecuteSQL2(mainQry, spErr, sqlRow)
End Function




