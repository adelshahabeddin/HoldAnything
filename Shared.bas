Attribute VB_Name = "SharedMod"
Option Explicit

'20170720
Public lastrow As Integer
Public lastcol As Integer

Public fullINpath As String
Public fullOUTpath As String
Public inputPath As String
Public inputFile As String
Public destPath As String
Public finalPRV As String
Public GS_8 As String
Public GS_8_type As String
Public GS_8_hcfa As String
Public ChooseClient As String
Public SPerror, QRYerror, writeClaimErr, flgShowAgain, flgDoKeyword, flgKeywordComplete As String
Public flgProcessAgain, flgReleaseNonParIfPar As String
Public flgTinOfficeAddrXref As String
Public flgCheckExt, flgSkipNames, flgName_as_Office, flgCreate_Dup_Office_Rec, flgTinNoMasterRec, flgProviderSpecSplit, strOffice_Sent, flgHCPZeros, flgIgnoreT1, flgClientBilling, flgClient_Export_Format As String
Public flgNewKey, flgClientDir, flgClientDir_RP, flgClientIndependent, flgIRoute, flgAbort, flg627Rec, flgPPOfromHCP, flgPPOfromSBR, flgTinSwitch, flgSBRoverHCP, flgExportErrors, flgIgnore87info, flgIgnore77info, flgRelease_all_85, flg85NPIflag, flgOONT1ok As String
Public STRCLIENT_CODE As String
Public flgPPO_Routing
Public flgPPObyTinClient As String
Public flgNPIexport As String
Public flgUpdateHeader, flgUpdateSE As String
Public strNSub_ID_Code40, strNSub_ID_Code As String
Public strCN1, cn1fromclaim As String
Public prgDB, prgUser, prgPass, prgZP4 As String
Public shConn As New ADODB.Connection
Public cntDegree, cntSpec, cntPlan, cntPPO, cntOutbound, cntErrors, cntReversal As Integer
Public cntPRV, cntCLMgroup, cntClaims, cntClaims1, cntBLIErr As Integer
Public cntExternalUpdate, cntExternalDelete, cntExternalNonPar As Integer
Public REPORT_rows, REPORT_curr, failFrmReport As Integer
Public Const REPORT_cols = 33
Public strFILE, strFILE1, strFILEchekka, viewTable, strKeyTable, strErrDescript, strPPOFile, strFILE_RP As String
Public strTIN_FILE '20150413, for advantek getting a tin file of new tins
'20121017 - djs - just a test to make keys
Public strKeyFile As String
Public strImportFailed, strLong1, strShort1, strShort2, strLongName As String
Public rsReport As ADODB.Recordset
Public rsReversal As New ADODB.Recordset
Public rsSBRoverHCP As New ADODB.Recordset
Public spErr, spCount, sqlRes, sqlRow
Public rsfiles As New ADODB.Recordset
Public strDB As String
Public flgRecreateErrors, flgFaRecreateErrors As String '20121003 - djs to allow errors to be recreated when we have add a new valid address
Public flgDuplicateFileDetected As String '20121004 - djs to notify of duplicate file being processed.
Public flgSecondaryIsZeroBackToPopulate As String
Public integerOfFileSelected As Integer

Public cntNetworkB, cntNetworkA, cntNetworkD As Integer
Public cntProviderB, cntProviderA, cntProviderD As Integer

Public errormessage() As String
Public abortfileprocessing As Integer ' actually boolean; gets set by Stop button

Public Const MAXTABS% = 50 ' arbitrary maximum number of tabs we'll scan for
Public tabposition(MAXTABS%) As Integer ' filled by findtabs procedure
Public currenttabcount As Integer ' determined by findtabs procedure

Public flgGOTO As String 'use this as a call to the GoTo

Public frmDataErrii As Integer
Public Error_value_to_fix As String
Public Error_value_to_fix_a2 As String

Public HowManyFiles As Integer 'this will give us the number of the files we have to run.
Public counter As Integer ' this will give us the file number in queue we are on.
Public CurrentFileNumber As Integer 'tells us the number of the file we are on.

'20130214 - making redoflag a public
Public ReDoFlag  As String

'20130215 - credentials for Surehit Processing Login
Public SH_username, SH_password, SH_Login As String
'20231106 - check to see if the surehit processor is an "Admin"
Public SH_Administrator As String

'20130220 - flag for RE-releasing record if SPEC is different than what was previously sent
Public flgReleaseSpecIfDifferent As String

'20130226 - flag for determining if address was fixed or if we just hit continue.
Public strAddrFixedOnForm As String
'Public strOfficeFixedOnForm As String

'20130520 - new Governmpent_NPI connection
Public npConn As New ADODB.Connection

'20130926
Public flgCreate_LXBLICPV_file, flgSkip_BLICLM_File_Export As String

'20140227- used for switching Address on specific tin
Public flgClientTinAddrSwitch

'20140311 - added flgCreate_999 to multi:
Public flgCreate_999 As String '20130925 - will export a 999 file for claims where flag = Y
Public flg999_IK5 As String '20140409 - will export IK5 instead of AK5 when we create 999 files

'20140428 - added for Luminx (Allegiance) clients
Public flgPopulateFacNameExport, flgPRCZIP, flgSpecIgnorePRVBI, flgRetePay_Export As String

'20150729 - added for encrypted key option.  (for Allegeant at first)
Public flgEncryptedKey As String

'20140502 '20140317 - added for BCBS Alx_Cypress (20140324 - prod)
Public flgBeg_Of_Key, flgNO_1099, flgBeg_Of_Key_PPO As String

'20140502 '20140319 - added for BCBS ALX_Cypress (and other luminx cypress) (20140324 - prod)
Public flgTinXref As String

'20141014 20150116
Public flgPlaceOfServiceLookup As String
'20150605
Public flgAdvantekPlaceOfServiceException As String

'20161215
Public flgLookAtHCP14 As String

'20140513 - to make Allegiance have same export possibility as ACS
Public flgUseLuminx2 As String '20130307 - used to say that we will export using Luminx2 table with more fields.
Public flgMove85toFAwhen87 As String '20130321 - used to move the 85 to FA when we have 87 address - ACS
Public flgUseTinException As String '20140522 - hits the ExternalDBs.TIN_Exeption table when it's a Y - appears to be ALX_CYP053.

'20140627 - from ACS Luminx prog
Public flg_CLM08 As String '20131017 - will change CLM08 from N to Y for nonPAR or T1 where flag = Y

'20141119 - to make exported files have prepended export name - ACS158 and CCM070 currently
Public flgPrePend_PRV As String '20141119 - this will be the value up to (25 chars) prepend the exported filenames with.
Public flgPrePend_BLI As String '20141119 - this will be the value up to (25 chars) prepend the exported filenames with.

'20140717 - 20150122 for advantek to ignore specs from claim
Public flgIgnorePRVBI As String

'20150911 - for IBA, this will create all bli error keys the same
Public flgDefaultErrorKey As String

'20160614 20160603 - for NCAS, give us the option to hit special requested logic to mark certain recs bad if come in on inbound in 85/87/77 fields.
Public flgInboundError As String

'20160620 / 20160823 - for IBA at teh moment, gives us option to export all unique from Secondary.
Public flgAllFromSecondary As String

'20150902 - need to set an alternate run location for GrandSlam if the database cannot be accessed.
Public flgAltKickoff As String

'20160907 - 20160826 - this will ignore 82 names on UB (223) files
Public flgNo82onUB As String

'20161013 - VBA has requested that we do not send new NPIs on providers sent
Public flgIgnoreNewNPIRelease As String

'20160330/20161107/20170627 - need a flag to determine if we want to use 82*2*NAME IS ALL HERE**** to be parsed out as well
Public flg82_2_Name_Check As String

'20170628 - we set this flg on the client level, if "Y" then we will do a percent match on the created key
Public flgPercentMatchKey As String

'20170711 - we set this flg on the client level, if "Y" then we will look at PPO Effective_Date from EDI_Networks,
'assigning the highest effective rather than re-release only because the effective_date change
'we would still re-release if there is a new NPI though.
Public flgUse_Network_Cleanup_Dates As String

'20170731 - we set this flag on the client level, if "Y" then we will record step times to complete the files for
'the client.  This will be useful to see the amount of time being used to complete each section.  We can then take that
'time recording and adjust our logic to be more time efficient
Public flgRecordProcessingTime As String

'20170830 - this flag, if "Y" will have us use the Identity key value instead of the 20+ character BLI_ID.
'we are to use this for new clients, like we do for EBMS currently.
Public flgUse_BLI_Key_Xref As String

'20170905 - this flag, will allow us to export special exports if the client requests - other than eldo/lux/vba, but rather a propreitary format
Public flgSpecialExport As String


Public StartTime1, EndTime1, StartTime2, EndTime2, StartTime3, EndTime3, StartTime4, EndTime4
Public StartTime5, EndTime5, StartTime6, EndTime6, StartTime7, EndTime7, StartTime8, EndTime8
Public StartTime9, EndTime9, StartTime10, EndTime10, StartTime11, EndTime11, StartTime12, EndTime12
Public StartTime13, EndTime13, StartTime14, EndTime14, StartTime15, EndTime15


'20170929 - set a flag to do degree fulfillment from Gov NPI
Public flgDegreeFulfillment As String

'20171012 - set flag for all clients to track the first time we see a provider
Public flgInitial_Provider_Intro_Tracking As String

'20171129 - set flag to look at next HCP line to get HCP04 if current is blank or null
Public flgNextHCPIfBlank04 As String

'20180103 - for Benesys Troy - we will allow Degrees to be exported on facility records.
Public flgFacility_Degree

'20180202 - for VBA - allows us to pass the Bill NPI when we do not have ANY 82_NPI nor 82_Name
Public flgVBABillNPInoRenderingInfo

'20180313 - flg to notify client on error report, but not create an error record, of transposed tins
Public flgTransposedTin
Public flgTransposedTinError

'20181108 - flag introduced by BPA to fulfil all specs, but if no luck, then resort back to what was on the 837
Public flgGOVSpecElseRollback837 As String

'20190221/20190325 - Requested by Allegiance, applied within ReadDataIn_LUX
Public flgReadNext82forNPILogic As String
Public flgReadNext82 As String

Public strStep, UpdateType, ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_County, ZP4_Errors, ZP4_Leftovers, ZP4_DPVConfirm As String
Public strFrmOffice, strFrmLast, strFrmFirst, strFrmMiddle, strFrmSuffix, strFrmDegree, strFrmNPI As String
Public intKeywordRowSelect As Integer
Public strWeReallyDoubleClickedKeyword As String
Public strRefreshKeywordAfterFullNameXref As String

'20180706 - new variables for correcting addresses
Public strfrm85Office, strfrmFAOffice, strfrmRenderingName, strfrmAddr1_in, strfrmAddr2_in, strfrmCity_in, strfrmState_in, strfrmZip_in As String
Public strFromKeyWords_No_GOVNPI_Match As String
'20180614
Public strAddressCorrection As String
Public strShowAddressesAgain As String
Public strWeAreDoneWithAddresses As String
'20180812 - office selection string
Public str837orGOVOffice As String

'20181015 - Office or Name viewing
Public strShowOfficeOrNames As String
Public strWeAreLazy As String

'20181023 - flags for what we've done X-refs
Public strGlobalMadeOfficeXref As String
Public strGlobalMadeNameXref As String

'20190128/20190325 - this is for new logic that will allow us to begin exporting keys with an identity
'this will allow old keys to continue with old key, but new keys will have identity
Public flg_New_Keys_Get_Xref As String

'20200717 - this is for new key logic that will incorporate the full TIN in the key
'as opposed to just the first 4 being the last 4 of the TIN.  This will eliminate
'the Transposed TIN issues.
Public flgFullTinInKey As String

'20200821 - if this is a Y then we will not pass eff and terms for nonPar entries.
Public flgNonParNoEffNoTerm As String

'20200821 - new flag that will give identity when we have a new key
Public flgNewRecsWithDifferentTinGetIdentityKey As String

'20200929 - new flag that will give identity when we have a new key
Public flgNewRecsWithDifferentNPIGetIdentityKey As String

'20200929 - new flag that will give identity when we have a new key
Public flgNewRecsWithDifferentOfficeGetIdentityKey As String


'20200914  Create a flag for releasing if the key is the same, but the office is different
'Public flgRleaseDifferentOffice As String

'20201012 - adding a flag flgEnhancedClient to say whether or not the client is under these new matching procedures
Public flgEnhancedClient As String

'20201223 - adding globally
Public myValidator As Object
Public myAddress As String

'20210629 - adding WLT Name as Office flag.  Will be standard going forward
Public flgWLTNameAsOffice As String

'20210708 - Indecs has requested we create the Office as the main record, and the physician is the supplemental record.
Public flgOfficeMainPhysSupp As String
'20210806 - Indecs has requested we create the Office as the main record, and the facility is the supplemental record.
Public flgOfficeMainFacSupp As String

'20220323
Public flgUseSurehitViewer As String
Public flgExportBothNPIs As String

'20220505
Public flgWLTPTEType As String

'20220721
Public flgOnly82NPIOnPhys As String


'20230214 - "IW-107" remove invalid/not found NPI numbers from the provider load.
Public flgRemoveImproperNPI As String
Public flgVBAoverwriteLocNameAddrWithBill As String 'going live 20231016
Public flgDefaultKeyXref As String 'going live 20231218

'20240422 - flgppo_from_NTE - this will allow us to pull the PPO from the NTE segment
Public flgppo_from_NTE As String







Function ShortDelay()
    Dim LTime
    LTime = Timer()
    While Timer() - LTime < 1
    Wend
End Function

Function ExecuteSQL(vQry As Variant, rsmodal As Variant, ColNames As Variant) As Integer

Dim cnn As ADODB.Connection
Dim rst As ADODB.Recordset
Dim sTokens() As String

Dim strDSN As String
Dim SQL As String
Dim result As Integer
Dim i As Integer

    On Error GoTo ExecuteSQL_Error

    SQL = vQry

    sTokens = Split(SQL)

    If InStr("DBCC, CREATE, INSERT, DELETE, UPDATE, DROP", UCase$(sTokens(0))) Then
       shConn.Execute SQL
    End If
    If InStr("SELECT", UCase$(sTokens(0))) Then
       Set rst = New ADODB.Recordset
       rst.CursorType = adOpenKeyset
       rst.CursorLocation = adUseClient
       rst.LockType = adLockOptimistic
       rst.Open vQry, shConn, , , adCmdText

       ReDim ColNames(rst.Fields.count - 1)

       For i = 0 To rst.Fields.count - 1
         ColNames(i) = rst.Fields(i).Name
       Next i
       rsmodal = rst.GetRows(adGetRowsRest)
       rst.Close
       Set rst = Nothing
    End If

If Err.Number = 0 Then
   result = 0
   ExecuteSQL = result
End If

exitsql_exit:

Set cnn = Nothing
Exit Function

ExecuteSQL_Error:
 If Err.Number <> 0 Then
    result = 1
    ExecuteSQL = result
    strErrDescript = Err.Description
    '20170630  - added our error checking to not notify for duplicate, or pre-existing tables when creating.
    If InStr("CREATE TABLE", UCase$(sTokens(0))) And strErrDescript Like "*There is already an object named*" Then
      Err.Number = 0
      result = 0
      strErrDescript = ""
    End If
    
End If
Resume exitsql_exit

End Function

Function ExecuteSQL2(vQry As Variant, myERR As Variant, myROWS As Variant) As Integer
    Dim SQL As String
    On Error GoTo ExecuteSQL2_Error

    SQL = vQry
    shConn.Execute SQL, myROWS
    ExecuteSQL2 = 0

ExitESQL2_exit:
    Exit Function

ExecuteSQL2_Error:
    myERR = "Unknown VB error executing Qry **" & SQL & "**"
    ExecuteSQL2 = 2
    If Err.Number <> 0 Then
        myERR = "SQL Error on **" & SQL & "**" & vbCrLf & Err.Number & vbCrLf & Err.Description
        ExecuteSQL2 = 2
        
    '20170630 - we can include this here:
    '20170731 - need to let Process_Report duplicates be known
    If myERR Like "*Cannot insert duplicate key in object 'dbo.Process_Report'*" Then
        GoTo ExitESQL2_exit
    End If
    
    If myERR Like "*Duplicate key was ignored." Or myERR Like "*duplicate*" Then
        ExecuteSQL2 = 0
        myERR = ""
        GoTo ExitESQL2_exit
    End If

    End If
    Resume ExitESQL2_exit
End Function
Function ExecuteSQL3(vQry3 As Variant, rsmodal3 As Variant, ColNames3 As Variant) As Integer

Dim cnn3 As ADODB.Connection
Dim rst3 As ADODB.Recordset
Dim sTokens3() As String

Dim strDSN3 As String
Dim SQL3 As String
Dim result3 As Integer
Dim i3 As Integer

    On Error GoTo ExecuteSQL_Error3

    SQL3 = vQry3

    sTokens3 = Split(SQL3)

    If InStr("DBCC, CREATE, INSERT, DELETE, UPDATE, DROP", UCase$(sTokens3(0))) Then
       shConn.Execute SQL3
    End If
    If InStr("SELECT", UCase$(sTokens3(0))) Then
       Set rst3 = New ADODB.Recordset
       rst3.CursorType = adOpenKeyset
       rst3.CursorLocation = adUseClient
       rst3.LockType = adLockOptimistic
       rst3.Open vQry3, shConn, , , adCmdText

       ReDim ColNames(rst3.Fields.count - 1)

       For i3 = 0 To rst3.Fields.count - 1
         ColNames(i3) = rst3.Fields(i3).Name
       Next i3
       rsmodal3 = rst3.GetRows(adGetRowsRest)
       rst3.Close
       Set rst3 = Nothing
    End If

If Err.Number = 0 Then
   result3 = 0
   ExecuteSQL3 = result3
End If

exitsql_exit:

Set cnn3 = Nothing
Exit Function

ExecuteSQL_Error3:
 If Err.Number <> 0 Then
    result3 = 1
    ExecuteSQL3 = result3
    strErrDescript = Err.Description
End If
Resume exitsql_exit

End Function
Function ExecuteSP(vStored As Variant, myERR As Variant) As Integer
    Dim SQL As String
    Dim oldErr As String
    On Error GoTo ExecuteSP_Error

    oldErr = myERR
    myERR = ""
    SQL = vStored
    shConn.Execute (SQL)
    ExecuteSP = 0
    If Len(oldErr) > 0 Then
        myERR = oldErr
    End If
ExitESP_exit:
    Exit Function

ExecuteSP_Error:
    myERR = "Unknown VB error executing SP **" & SQL & "**"
    ExecuteSP = 2
    'If Err.Number <> 0 Then
    '    myERR = "SP Error on **" & sql & "**" & vbCrLf & Err.Number & vbCrLf & Err.Description
    '    ExecuteSP = 2
    'End If
    '20120207 - this is where it errors
    '?err.Description
    '[Microsoft][ODBC SQL Server Driver][SQL Server]Violation of PRIMARY KEY constraint 'PK_EDI_Providers_1'.
    'Cannot insert duplicate key in object 'dbo.EDI_Providers'.
    If Len(Err.Description) > 0 Then
        If InStr(1, UCase(Err.Description), "DUPLICATE") = 0 Then
            myERR = "SP Error on **" & SQL & "**" & vbCrLf & Err.Number & vbCrLf & Err.Description
            ExecuteSP = 2
        Else
            Err.Number = 0
            ExecuteSP = 0
            myERR = ""
        End If

    End If
    Resume ExitESP_exit
End Function


Function DataStripping(strread As Variant, ByRef aData() As String) As String
            Dim i, iSkip, ipos As Integer
            iSkip = 0
            For i = 0 To 13
               ipos = InStr(strread, "*")
               If ipos = 0 Then
                  If iSkip = 0 Then
                     aData(i) = strread
                     If Right(aData(i), 1) = "~" Then
                          aData(i) = Left(aData(i), Len(aData(i)) - 1)
                     End If
                     iSkip = iSkip + 1
                  End If
               ElseIf ipos <> 0 Then
                  aData(i) = Left(strread, ipos - 1)
                  If Right(aData(i), 1) = "~" Then
                          aData(i) = Left(aData(i), Len(aData(i)) - 1)
                 End If
                  strread = Right(strread, Len(strread) - ipos)
               End If
            Next
End Function
Function DataStrippingUHADefaultPPO(strread As Variant, ByRef aData() As String) As String
            Dim i, iSkip, ipos As Integer
            iSkip = 0
            For i = 0 To 13
               ipos = InStr(strread, "|")
               If ipos = 0 Then
                  If iSkip = 0 Then
                     aData(i) = strread
                     If Right(aData(i), 1) = "~" Then
                          aData(i) = Left(aData(i), Len(aData(i)) - 1)
                     End If
                     iSkip = iSkip + 1
                  End If
               ElseIf ipos <> 0 Then
                  aData(i) = Left(strread, ipos - 1)
                  'If Right(aData(i), 1) = "~" Then
                  '        aData(i) = Left(aData(i), Len(aData(i)) - 1)
                  'End If
                  strread = Right(strread, Len(strread) - ipos)
               End If
            Next
End Function
Function DataStrippingHCP(strread As Variant, ByRef aDataHCP() As String) As String
            Dim i, iSkip, ipos As Integer
            iSkip = 0
            For i = 0 To 15
               ipos = InStr(strread, "*")
               If ipos = 0 Then
                  If iSkip = 0 Then
                     aDataHCP(i) = strread
                     If Right(aDataHCP(i), 1) = "~" Then
                          aDataHCP(i) = Left(aDataHCP(i), Len(aDataHCP(i)) - 1)
                     End If
                     iSkip = iSkip + 1
                  End If
               ElseIf ipos <> 0 Then
                  aDataHCP(i) = Left(strread, ipos - 1)
                  If Right(aDataHCP(i), 1) = "~" Then
                          aDataHCP(i) = Left(aDataHCP(i), Len(aDataHCP(i)) - 1)
                 End If
                  strread = Right(strread, Len(strread) - ipos)
               End If
            Next
End Function
Function DataStripping16(strread As Variant, ByRef aDataBig() As String) As String
'20130820
            Dim i, iSkip, ipos As Integer
            iSkip = 0
            For i = 0 To 17
               ipos = InStr(strread, "*")
               If ipos = 0 Then
                  If iSkip = 0 Then
                     aDataBig(i) = strread
                     If Right(aDataBig(i), 1) = "~" Then
                          aDataBig(i) = Left(aDataBig(i), Len(aDataBig(i)) - 1)
                     End If
                     iSkip = iSkip + 1
                  End If
               ElseIf ipos <> 0 Then
                  aDataBig(i) = Left(strread, ipos - 1)
                  If Right(aDataBig(i), 1) = "~" Then
                          aDataBig(i) = Left(aDataBig(i), Len(aDataBig(i)) - 1)
                 End If
                  strread = Right(strread, Len(strread) - ipos)
               End If
            Next
End Function
Function DataStripping20(strread As Variant, ByRef aDataBig() As String) As String
'20130820
            Dim i, iSkip, ipos As Integer
            iSkip = 0
            For i = 0 To 21
               ipos = InStr(strread, "*")
               If ipos = 0 Then
                  If iSkip = 0 Then
                     aDataBig(i) = strread
                     If Right(aDataBig(i), 1) = "~" Then
                          aDataBig(i) = Left(aDataBig(i), Len(aDataBig(i)) - 1)
                     End If
                     iSkip = iSkip + 1
                  End If
               ElseIf ipos <> 0 Then
                  aDataBig(i) = Left(strread, ipos - 1)
                  If Right(aDataBig(i), 1) = "~" Then
                          aDataBig(i) = Left(aDataBig(i), Len(aDataBig(i)) - 1)
                 End If
                  strread = Right(strread, Len(strread) - ipos)
               End If
            Next
End Function
Function DataStripping15(strread As Variant, ByRef aData() As String) As String
'djs - 20091230 - because i = 0 to 13 was just not enough, needed 2 more.
            Dim i, iSkip, ipos As Integer
            iSkip = 0
            For i = 0 To 15
               ipos = InStr(strread, "*")
               If ipos = 0 Then
                  If iSkip = 0 Then
                     aData(i) = strread
                     If Right(aData(i), 1) = "~" Then
                          aData(i) = Left(aData(i), Len(aData(i)) - 1)
                     End If
                     iSkip = iSkip + 1
                  End If
               ElseIf ipos <> 0 Then
                  aData(i) = Left(strread, ipos - 1)
                  If Right(aData(i), 1) = "~" Then
                          aData(i) = Left(aData(i), Len(aData(i)) - 1)
                 End If
                  strread = Right(strread, Len(strread) - ipos)
               End If
            Next
End Function
Function DataStripping25(strread As Variant, ByRef aDataBig() As String) As String
'20131017 - this is for storing the clm segment

            Dim i, iSkip, ipos As Integer
            iSkip = 0
            For i = 0 To 25
               ipos = InStr(strread, "*")
               If ipos = 0 Then
                  If iSkip = 0 Then
                     aDataBig(i) = strread
                     If Right(aDataBig(i), 1) = "~" Then
                          aDataBig(i) = Left(aDataBig(i), Len(aDataBig(i)) - 1)
                     End If
                     iSkip = iSkip + 1
                  End If
               ElseIf ipos <> 0 Then
                  aDataBig(i) = Left(strread, ipos - 1)
                  If Right(aDataBig(i), 1) = "~" Then
                          aDataBig(i) = Left(aDataBig(i), Len(aDataBig(i)) - 1)
                 End If
                  strread = Right(strread, Len(strread) - ipos)
               End If
            Next
End Function
Public Function GetName(ByVal strPARM As String) As String


 Dim sTokens() As String
 Dim lngloop As Long
 Dim strResult As String
 Dim nRows As Integer
 Dim ichar As Integer

'20210428 - lets not do hypen removal if its "PO BOX"
If strPARM Like "PO BOX*" Then
 For ichar = 33 To 44
    strPARM = RemovePunct(strPARM, Chr(ichar))
 Next ichar
 For ichar = 46 To 47
    strPARM = RemovePunct(strPARM, Chr(ichar))
 Next ichar
Else
 For ichar = 33 To 47
    strPARM = RemovePunct(strPARM, Chr(ichar))
 Next ichar
End If
'20210428

 For ichar = 58 To 64
    strPARM = RemovePunct(strPARM, Chr(ichar))
 Next ichar

 For ichar = 91 To 96
    strPARM = RemovePunct(strPARM, Chr(ichar))
 Next ichar

 For ichar = 123 To 126
    strPARM = RemovePunct(strPARM, Chr(ichar))
 Next ichar

          sTokens = Split(strPARM)
             strResult = ""
             For lngloop = LBound(sTokens) To UBound(sTokens)
               If Not UCase(sTokens(lngloop)) = "" Then
                 strResult = Trim(strResult) & " " & Trim(UCase(sTokens(lngloop)))
               End If
             Next
         GetName = strResult
End Function
Public Function GetName_forNames(ByVal strPARM As String) As String


 Dim sTokens() As String
 Dim lngloop As Long
 Dim strResult As String
 Dim nRows As Integer
 Dim ichar As Integer

 '20140815 - DJS - gerard says to keep the hyphen(45) in first names so it doesnt get parsed out to middle init.
 'orig
 'For ichar = 33 To 47
 '   strPARM = RemovePunct(strPARM, Chr(ichar))
 'Next ichar

 For ichar = 33 To 44
    strPARM = RemovePunct(strPARM, Chr(ichar))
 Next ichar

 For ichar = 46 To 47
    strPARM = RemovePunct(strPARM, Chr(ichar))
 Next ichar
 '20140815 - end

 For ichar = 58 To 64
    strPARM = RemovePunct(strPARM, Chr(ichar))
 Next ichar

 For ichar = 91 To 96
    strPARM = RemovePunct(strPARM, Chr(ichar))
 Next ichar

 For ichar = 123 To 126
    strPARM = RemovePunct(strPARM, Chr(ichar))
 Next ichar

          sTokens = Split(strPARM)
             strResult = ""
             For lngloop = LBound(sTokens) To UBound(sTokens)
               If Not UCase(sTokens(lngloop)) = "" Then
                 strResult = Trim(strResult) & " " & Trim(UCase(sTokens(lngloop)))
               End If
             Next
         GetName_forNames = strResult
End Function
Public Function GetNameNumericOnly(ByVal strPARM As String) As String
'20130107 - used to only keep numeric values, for TINs

 Dim sTokens() As String
 Dim lngloop As Long
 Dim strResult As String
 Dim nRows As Integer
 Dim ichar As Integer

 For ichar = 32 To 47
    strPARM = RemovePunct(strPARM, Chr(ichar))
 Next ichar

 For ichar = 58 To 126
    strPARM = RemovePunct(strPARM, Chr(ichar))
 Next ichar


          sTokens = Split(strPARM)
             strResult = ""
             For lngloop = LBound(sTokens) To UBound(sTokens)
               If Not UCase(sTokens(lngloop)) = "" Then
                 strResult = Trim(strResult) & "" & Trim(UCase(sTokens(lngloop)))
               End If
             Next
         GetNameNumericOnly = strResult
End Function

Public Function RemovePunct(ByVal sInput As String, ByVal schar As String) As String
    On Error Resume Next
    RemovePunct = Replace(sInput, schar, " ")
End Function

Function Error_Message(ePrompt As String)
    If Len(QRYerror) > 0 Then
        MsgBox (ePrompt & " (SQL: " & QRYerror & ")")
    Else
        MsgBox (ePrompt & " (SP: " & SPerror & ")")
    End If
    QRYerror = ""
    SPerror = ""
End Function

Function Step_Complete(i As Integer, sMsg As String)
        frmMain.Checky(i).Visible = True
        frmMain.lblStep(i).ForeColor = QBColor(4)
        frmMain.lblStep(i).FontBold = True
        frmMain.lblStep(i).Refresh
        frmMain.lblStep(i).Caption = sMsg
        frmMain.lblStep(i).Visible = True
End Function

Function GetSecrets()

Dim secretsIn, i
Dim fs As New FileSystemObject
Dim objTsIn
Dim thisFile, junk As String

'thisFile = App.Path & "\claim.ini"
'20240614 - testing, we will be testing the new BLI-SDC-SQL01 machine
'thisFile = App.Path & "\claim_SDC-SQL01.ini"
'20240822 - just update the original claim.ini file, that's what we had done, but correcting for this update.
thisFile = App.Path & "\claim.ini"
Open thisFile For Input As #1
    Line Input #1, junk
    Line Input #1, junk
    Line Input #1, prgDB
    Line Input #1, prgUser
    Line Input #1, prgPass
    Line Input #1, prgZP4
Close #1
End Function

Function SureHit_Conn()
    Dim gbl_databasename As String
    Dim strDSN As String

    On Error GoTo ErrorHandler
    '20090819 - DJS - had to change from "SUREHIT" to "SUREHIT_REC" - not
    gbl_databasename = "SUREHIT"

    strDSN = "driver={SQL Server};" & "server=" & prgDB & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    shConn.ConnectionString = strDSN
    shConn.CommandTimeout = 3000
    shConn.ConnectionTimeout = 3000
    shConn.Open
    'frmMain.lblTitle = "SureHit Slim 1.70 - " & prgDB
    frmMain.lblTitle = frmMain.lblTitle & "  -  " & prgDB
ErrorExit:
    Exit Function
ErrorHandler:
    MsgBox ("Unable to establish database connection (" & Err.Description & ")")
    Resume ErrorExit
End Function
Function GOVNPI_Conn()
    Dim gbl_databasename As String
    Dim strDSN As String

    On Error GoTo ErrorHandler

    gbl_databasename = "GOV_NPI"

    'strDSN = "driver={SQL Server};" & "server=" & "SQL2\Provider_Data" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    '20150615 - Dave and Joel made alternate for new server
    '20150521 - since going out to another server, need the password for that server.
    '20150715 - made live prior to server migration.
    'strDSN = "driver={SQL Server};" & "server=" & "SQL2\Government_NPI" & ";" & "uid=" & "sa" & ";" & "pwd=" & "pumpkin" & ";" & "database=" & gbl_databasename
    '20180404 - SQL2\Government_NPI is changing to BLI-SQL05\Virtual_Network
    'strDSN = "driver={SQL Server};" & "server=" & "SQL2\Government_NPI" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL05\Virtual_Network" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    '20241025 - GOVNPI has been moved to the Surehit Instance (where we're running from)
    strDSN = "driver={SQL Server};" & "server=" & "BLI-SDC-SQL01\Surehit" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename

    
    npConn.ConnectionString = strDSN
    npConn.CommandTimeout = 3000
    npConn.ConnectionTimeout = 3000
    npConn.Open
    'frmMain.lblTitle = "SureHit Slim 1.70.01 - " & prgDB
ErrorExit:
    Exit Function
ErrorHandler:
    MsgBox ("Unable to establish database connection (" & Err.Description & ")")
    Resume ErrorExit
End Function
Function Beechstreet_Conn()
    Dim gbl_databasename As String
    Dim strDSN As String

    On Error GoTo ErrorHandler

    'gbl_databasename = "GOV_NPI"
    gbl_databasename = "CAP027"
    'strDSN = "driver={SQL Server};" & "server=" & "SQL2\grandslam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    '20150715 - made live prior to server migration.
    
    '20150902 - differentiate between Kickoff and KickoffAlt
    'was just:  strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename

    If flgAltKickoff = "Y" Then
        strDSN = "driver={SQL Server};" & "server=" & "SQL2\GrandSlam" & ";" & "uid=" & "sa" & ";" & "pwd=" & "pumpkin" & ";" & "database=" & gbl_databasename
    Else
        '20151204 - Jason moved the databases to BLI-SQL01.  Making the change here, will be live 20151207
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
        '20180221 - changing to BLI-SQL05
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL03\GrandSlam" & ";" & "uid=" & "SA" & ";" & "pwd=" & "Base1load" & ";" & "database=" & gbl_databasename
        '20241029 - updated server to BLI-SDC-SQL05
        strDSN = "driver={SQL Server};" & "server=" & "BLI-SDC-SQL05\GrandSlam" & ";" & "uid=" & "SA" & ";" & "pwd=" & "B@seload1" & ";" & "database=" & gbl_databasename
    
    End If

    npConn.ConnectionString = strDSN
    npConn.CommandTimeout = 3000
    npConn.ConnectionTimeout = 3000
    npConn.Open
    'frmMain.lblTitle = "SureHit Slim 1.70.01 - " & prgDB
ErrorExit:
    Exit Function
ErrorHandler:
    MsgBox ("Unable to establish database connection (" & Err.Description & ")")
    Resume ErrorExit
End Function
Function IDP_Conn()
    Dim gbl_databasename As String
    Dim strDSN As String

    On Error GoTo ErrorHandler

    'gbl_databasename = "GOV_NPI"
    gbl_databasename = "IDP"
    'strDSN = "driver={SQL Server};" & "server=" & "SQL2\grandslam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    '20150715 - made live prior to server migration.
    'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    
    '20150902 - differentiate between Kickoff and KickoffAlt
    'was just:  strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename

    If flgAltKickoff = "Y" Then
        strDSN = "driver={SQL Server};" & "server=" & "SQL2\GrandSlam" & ";" & "uid=" & "sa" & ";" & "pwd=" & "pumpkin" & ";" & "database=" & gbl_databasename
    Else
        '20151204 - Jason moved the databases to BLI-SQL01.  Making the change here, will be live 20151207
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
        '20180221 - changing to BLI-SQL05
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL03\GrandSlam" & ";" & "uid=" & "SA" & ";" & "pwd=" & "Base1load" & ";" & "database=" & gbl_databasename
        '20241029 - updated server to BLI-SDC-SQL05
        strDSN = "driver={SQL Server};" & "server=" & "BLI-SDC-SQL05\GrandSlam" & ";" & "uid=" & "SA" & ";" & "pwd=" & "B@seload1" & ";" & "database=" & gbl_databasename

        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    End If
    
    
    npConn.ConnectionString = strDSN
    npConn.CommandTimeout = 3000
    npConn.ConnectionTimeout = 3000
    npConn.Open
    'frmMain.lblTitle = "SureHit Slim 1.70.01 - " & prgDB
ErrorExit:
    Exit Function
ErrorHandler:
    MsgBox ("Unable to establish database connection (" & Err.Description & ")")
    Resume ErrorExit
End Function
Function Conn_Conn()
    Dim gbl_databasename As String
    Dim strDSN As String

    On Error GoTo ErrorHandler

    'gbl_databasename = "GOV_NPI"
    gbl_databasename = "CONN"
    'strDSN = "driver={SQL Server};" & "server=" & "SQL2\grandslam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    '20150715 - made live prior to server migration.
    'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    
    '20150902 - differentiate between Kickoff and KickoffAlt
    'was just:  strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename

    If flgAltKickoff = "Y" Then
        strDSN = "driver={SQL Server};" & "server=" & "SQL2\GrandSlam" & ";" & "uid=" & "sa" & ";" & "pwd=" & "pumpkin" & ";" & "database=" & gbl_databasename
    Else
        '20151204 - Jason moved the databases to BLI-SQL01.  Making the change here, will be live 20151207
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
        '20180221 - changing to BLI-SQL05
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL03\GrandSlam" & ";" & "uid=" & "SA" & ";" & "pwd=" & "Base1load" & ";" & "database=" & gbl_databasename
        '20241029 - updated server to BLI-SDC-SQL05
        strDSN = "driver={SQL Server};" & "server=" & "BLI-SDC-SQL05\GrandSlam" & ";" & "uid=" & "SA" & ";" & "pwd=" & "B@seload1" & ";" & "database=" & gbl_databasename
        
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    End If
    
    npConn.ConnectionString = strDSN
    npConn.CommandTimeout = 3000
    npConn.ConnectionTimeout = 3000
    npConn.Open
    'frmMain.lblTitle = "SureHit Slim 1.70.01 - " & prgDB
ErrorExit:
    Exit Function
ErrorHandler:
    MsgBox ("Unable to establish database connection (" & Err.Description & ")")
    Resume ErrorExit
End Function
Function PHCS_Conn()
    Dim gbl_databasename As String
    Dim strDSN As String

    On Error GoTo ErrorHandler

    'gbl_databasename = "GOV_NPI"
    gbl_databasename = "PHC027"
    'strDSN = "driver={SQL Server};" & "server=" & "SQL2\grandslam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    '20150715 - made live prior to server migration.
    'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    
    '20150902 - differentiate between Kickoff and KickoffAlt
    'was just:  strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename

    If flgAltKickoff = "Y" Then
        strDSN = "driver={SQL Server};" & "server=" & "SQL2\GrandSlam" & ";" & "uid=" & "sa" & ";" & "pwd=" & "pumpkin" & ";" & "database=" & gbl_databasename
    Else
        '20151204 - Jason moved the databases to BLI-SQL01.  Making the change here, will be live 20151207
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
        '20180221 - changing to BLI-SQL05
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL03\GrandSlam" & ";" & "uid=" & "SA" & ";" & "pwd=" & "Base1load" & ";" & "database=" & gbl_databasename
        '20241029 - updated server to BLI-SDC-SQL05
        strDSN = "driver={SQL Server};" & "server=" & "BLI-SDC-SQL05\GrandSlam" & ";" & "uid=" & "SA" & ";" & "pwd=" & "B@seload1" & ";" & "database=" & gbl_databasename
        
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    End If
    
    npConn.ConnectionString = strDSN
    npConn.CommandTimeout = 3000
    npConn.ConnectionTimeout = 3000
    npConn.Open
    'frmMain.lblTitle = "SureHit Slim 1.70.01 - " & prgDB
ErrorExit:
    Exit Function
ErrorHandler:
    MsgBox ("Unable to establish database connection (" & Err.Description & ")")
    Resume ErrorExit
End Function
Function Multiplan_Conn()
    Dim gbl_databasename As String
    Dim strDSN As String

    On Error GoTo ErrorHandler

    'gbl_databasename = "GOV_NPI"
    gbl_databasename = "MUL027"
    'strDSN = "driver={SQL Server};" & "server=" & "SQL2\grandslam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    '20150715 - made live prior to server migration.
    'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    
    '20150902 - differentiate between Kickoff and KickoffAlt
    'was just:  strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename

    If flgAltKickoff = "Y" Then
        strDSN = "driver={SQL Server};" & "server=" & "SQL2\GrandSlam" & ";" & "uid=" & "sa" & ";" & "pwd=" & "pumpkin" & ";" & "database=" & gbl_databasename
    Else
        '20151204 - Jason moved the databases to BLI-SQL01.  Making the change here, will be live 20151207
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
        '20180221 - changing to BLI-SQL05
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL03\GrandSlam" & ";" & "uid=" & "SA" & ";" & "pwd=" & "Base1load" & ";" & "database=" & gbl_databasename
        strDSN = "driver={SQL Server};" & "server=" & "BLI-SDC-SQL05\GrandSlam" & ";" & "uid=" & "SA" & ";" & "pwd=" & "B@seload1" & ";" & "database=" & gbl_databasename
        
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    End If
    
    npConn.ConnectionString = strDSN
    npConn.CommandTimeout = 3000
    npConn.ConnectionTimeout = 3000
    npConn.Open
    'frmMain.lblTitle = "SureHit Slim 1.70.01 - " & prgDB
ErrorExit:
    Exit Function
ErrorHandler:
    MsgBox ("Unable to establish database connection (" & Err.Description & ")")
    Resume ErrorExit
End Function
Function HIN_Conn()
    Dim gbl_databasename As String
    Dim strDSN As String

    On Error GoTo ErrorHandler

    'gbl_databasename = "GOV_NPI"
    gbl_databasename = "HIN"
    'strDSN = "driver={SQL Server};" & "server=" & "SQL2\grandslam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    '20150715 - made live prior to server migration.
    'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename

    '20150902 - differentiate between Kickoff and KickoffAlt
    'was just:  strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename

    If flgAltKickoff = "Y" Then
        strDSN = "driver={SQL Server};" & "server=" & "SQL2\GrandSlam" & ";" & "uid=" & "sa" & ";" & "pwd=" & "pumpkin" & ";" & "database=" & gbl_databasename
    Else
        '20151204 - Jason moved the databases to BLI-SQL01.  Making the change here, will be live 20151207
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
        '20180221 - changing to BLI-SQL05
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL03\GrandSlam" & ";" & "uid=" & "SA" & ";" & "pwd=" & "Base1load" & ";" & "database=" & gbl_databasename
        '20241029 - updated server to BLI-SDC-SQL05
        strDSN = "driver={SQL Server};" & "server=" & "BLI-SDC-SQL05\GrandSlam" & ";" & "uid=" & "SA" & ";" & "pwd=" & "B@seload1" & ";" & "database=" & gbl_databasename
    
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    End If
    
    
    npConn.ConnectionString = strDSN
    npConn.CommandTimeout = 3000
    npConn.ConnectionTimeout = 3000
    npConn.Open
    'frmMain.lblTitle = "SureHit Slim 1.70.01 - " & prgDB
ErrorExit:
    Exit Function
ErrorHandler:
    MsgBox ("Unable to establish database connection (" & Err.Description & ")")
    Resume ErrorExit
End Function
Function HUT_Conn()
    Dim gbl_databasename As String
    Dim strDSN As String

    On Error GoTo ErrorHandler

    'gbl_databasename = "GOV_NPI"
    gbl_databasename = "HUT"
    'strDSN = "driver={SQL Server};" & "server=" & "SQL2\grandslam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    '20150715 - made live prior to server migration.
    'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename

    '20150902 - differentiate between Kickoff and KickoffAlt
    'was just:  strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename

    If flgAltKickoff = "Y" Then
        strDSN = "driver={SQL Server};" & "server=" & "SQL2\GrandSlam" & ";" & "uid=" & "sa" & ";" & "pwd=" & "pumpkin" & ";" & "database=" & gbl_databasename
    Else
        '20151204 - Jason moved the databases to BLI-SQL01.  Making the change here, will be live 20151207
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
        '20180221 - changing to BLI-SQL05
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL03\GrandSlam" & ";" & "uid=" & "SA" & ";" & "pwd=" & "Base1load" & ";" & "database=" & gbl_databasename
        '20241029 - updated server to BLI-SDC-SQL05
        strDSN = "driver={SQL Server};" & "server=" & "BLI-SDC-SQL05\GrandSlam" & ";" & "uid=" & "SA" & ";" & "pwd=" & "B@seload1" & ";" & "database=" & gbl_databasename
    
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    End If
    
    npConn.ConnectionString = strDSN
    npConn.CommandTimeout = 3000
    npConn.ConnectionTimeout = 3000
    npConn.Open
    'frmMain.lblTitle = "SureHit Slim 1.70.01 - " & prgDB
ErrorExit:
    Exit Function
ErrorHandler:
    MsgBox ("Unable to establish database connection (" & Err.Description & ")")
    Resume ErrorExit
End Function

Function Beech165_Conn()
    Dim gbl_databasename As String
    Dim strDSN As String

    On Error GoTo ErrorHandler

    'gbl_databasename = "GOV_NPI"
    gbl_databasename = "CAP165"
    'strDSN = "driver={SQL Server};" & "server=" & "SQL2\grandslam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    '20150715 - made live prior to server migration.
    'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    
    '20150902 - differentiate between Kickoff and KickoffAlt
    'was just:  strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename

    If flgAltKickoff = "Y" Then
        strDSN = "driver={SQL Server};" & "server=" & "SQL2\GrandSlam" & ";" & "uid=" & "sa" & ";" & "pwd=" & "pumpkin" & ";" & "database=" & gbl_databasename
    Else
        '20151204 - Jason moved the databases to BLI-SQL01.  Making the change here, will be live 20151207
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
        '20180221 - changing to BLI-SQL05
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL03\GrandSlam" & ";" & "uid=" & "SA" & ";" & "pwd=" & "Base1load" & ";" & "database=" & gbl_databasename
        '20241029 - updated server to BLI-SDC-SQL05
        strDSN = "driver={SQL Server};" & "server=" & "BLI-SDC-SQL05\GrandSlam" & ";" & "uid=" & "SA" & ";" & "pwd=" & "B@seload1" & ";" & "database=" & gbl_databasename
    
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    End If
    
    npConn.ConnectionString = strDSN
    npConn.CommandTimeout = 3000
    npConn.ConnectionTimeout = 3000
    npConn.Open
    'frmMain.lblTitle = "SureHit Slim 1.70.01 - " & prgDB
ErrorExit:
    Exit Function
ErrorHandler:
    MsgBox ("Unable to establish database connection (" & Err.Description & ")")
    Resume ErrorExit
End Function
Function Grandslam_Conn()
    Dim gbl_databasename As String
    Dim strDSN As String

    On Error GoTo ErrorHandler

    'gbl_databasename = "GOV_NPI"
    gbl_databasename = "PPOPRG"
    'strDSN = "driver={SQL Server};" & "server=" & "SQL2\grandslam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    '20150715 - made live prior to server migration.
    'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    
    '20150902 - differentiate between Kickoff and KickoffAlt
    'was just:  strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename

    If flgAltKickoff = "Y" Then
        strDSN = "driver={SQL Server};" & "server=" & "SQL2\GrandSlam" & ";" & "uid=" & "sa" & ";" & "pwd=" & "pumpkin" & ";" & "database=" & gbl_databasename
    Else
        '20151204 - Jason moved the databases to BLI-SQL01.  Making the change here, will be live 20151207
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
        '20180221 - changing to BLI-SQL05
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL03\GrandSlam" & ";" & "uid=" & "SA" & ";" & "pwd=" & "Base1load" & ";" & "database=" & gbl_databasename
        '20241029 - updated server to BLI-SDC-SQL05
        strDSN = "driver={SQL Server};" & "server=" & "BLI-SDC-SQL05\GrandSlam" & ";" & "uid=" & "SA" & ";" & "pwd=" & "B@seload1" & ";" & "database=" & gbl_databasename
    
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    End If
    
    
    npConn.ConnectionString = strDSN
    npConn.CommandTimeout = 3000
    npConn.ConnectionTimeout = 3000
    npConn.Open
    'frmMain.lblTitle = "SureHit Slim 1.70.01 - " & prgDB
ErrorExit:
    Exit Function
ErrorHandler:
    MsgBox ("Unable to establish database connection (" & Err.Description & ")")
    Resume ErrorExit
End Function
Function Grandslam_CFC_Conn()
    Dim gbl_databasename As String
    Dim strDSN As String

    On Error GoTo ErrorHandler

    'gbl_databasename = "GOV_NPI"
    gbl_databasename = "CFC"
    'strDSN = "driver={SQL Server};" & "server=" & "SQL2\grandslam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    '20150715 - made live prior to server migration.
    'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    
    '20150902 - differentiate between Kickoff and KickoffAlt
    'was just:  strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename

    If flgAltKickoff = "Y" Then
        strDSN = "driver={SQL Server};" & "server=" & "SQL2\GrandSlam" & ";" & "uid=" & "sa" & ";" & "pwd=" & "pumpkin" & ";" & "database=" & gbl_databasename
    Else
        '20151204 - Jason moved the databases to BLI-SQL01.  Making the change here, will be live 20151207
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
        '20180221 - changing to BLI-SQL05
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL03\GrandSlam" & ";" & "uid=" & "SA" & ";" & "pwd=" & "Base1load" & ";" & "database=" & gbl_databasename
        '20241029 - updated server to BLI-SDC-SQL05
        strDSN = "driver={SQL Server};" & "server=" & "BLI-SDC-SQL05\GrandSlam" & ";" & "uid=" & "SA" & ";" & "pwd=" & "B@seload1" & ";" & "database=" & gbl_databasename

        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    End If
    
    npConn.ConnectionString = strDSN
    npConn.CommandTimeout = 3000
    npConn.ConnectionTimeout = 3000
    npConn.Open
    'frmMain.lblTitle = "SureHit Slim 1.70.01 - " & prgDB
ErrorExit:
    Exit Function
ErrorHandler:
    MsgBox ("Unable to establish database connection (" & Err.Description & ")")
    Resume ErrorExit
End Function
Function Grandslam_ADV142_Conn()
    Dim gbl_databasename As String
    Dim strDSN As String

    On Error GoTo ErrorHandler

    'gbl_databasename = "GOV_NPI"
    gbl_databasename = "ADV142"
    'strDSN = "driver={SQL Server};" & "server=" & "SQL2\grandslam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    '20150715 - made live prior to server migration.
    'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    
    '20150902 - differentiate between Kickoff and KickoffAlt
    'was just:  strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename

    If flgAltKickoff = "Y" Then
        strDSN = "driver={SQL Server};" & "server=" & "SQL2\GrandSlam" & ";" & "uid=" & "sa" & ";" & "pwd=" & "pumpkin" & ";" & "database=" & gbl_databasename
    Else
        '20151204 - Jason moved the databases to BLI-SQL01.  Making the change here, will be live 20151207
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
        '20180221 - changing to BLI-SQL05
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL03\GrandSlam" & ";" & "uid=" & "SA" & ";" & "pwd=" & "Base1load" & ";" & "database=" & gbl_databasename
        '20241029 - updated server to BLI-SDC-SQL05
        strDSN = "driver={SQL Server};" & "server=" & "BLI-SDC-SQL05\GrandSlam" & ";" & "uid=" & "SA" & ";" & "pwd=" & "B@seload1" & ";" & "database=" & gbl_databasename

        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    End If
    
    npConn.ConnectionString = strDSN
    npConn.CommandTimeout = 3000
    npConn.ConnectionTimeout = 3000
    npConn.Open
    'frmMain.lblTitle = "SureHit Slim 1.70.01 - " & prgDB
ErrorExit:
    Exit Function
ErrorHandler:
    MsgBox ("Unable to establish database connection (" & Err.Description & ")")
    Resume ErrorExit
End Function
Function Grandslam_LFB_Conn()
    Dim gbl_databasename As String
    Dim strDSN As String

    On Error GoTo ErrorHandler

    'gbl_databasename = "GOV_NPI"
    gbl_databasename = "LFB"
    'strDSN = "driver={SQL Server};" & "server=" & "SQL2\grandslam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    '20150715 - made live prior to server migration.
    'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename

    '20150902 - differentiate between Kickoff and KickoffAlt
    'was just:  strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename

    If flgAltKickoff = "Y" Then
        strDSN = "driver={SQL Server};" & "server=" & "SQL2\GrandSlam" & ";" & "uid=" & "sa" & ";" & "pwd=" & "pumpkin" & ";" & "database=" & gbl_databasename
    Else
        '20151204 - Jason moved the databases to BLI-SQL01.  Making the change here, will be live 20151207
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
        '20180221 - changing to BLI-SQL05
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL03\GrandSlam" & ";" & "uid=" & "SA" & ";" & "pwd=" & "Base1load" & ";" & "database=" & gbl_databasename
        '20241029 - updated server to BLI-SDC-SQL05
        strDSN = "driver={SQL Server};" & "server=" & "BLI-SDC-SQL05\GrandSlam" & ";" & "uid=" & "SA" & ";" & "pwd=" & "B@seload1" & ";" & "database=" & gbl_databasename
    
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    End If
    
    npConn.ConnectionString = strDSN
    npConn.CommandTimeout = 3000
    npConn.ConnectionTimeout = 3000
    npConn.Open
    'frmMain.lblTitle = "SureHit Slim 1.70.01 - " & prgDB
ErrorExit:
    Exit Function
ErrorHandler:
    MsgBox ("Unable to establish database connection (" & Err.Description & ")")
    Resume ErrorExit
End Function
Function Grandslam_CFD_Conn()
    Dim gbl_databasename As String
    Dim strDSN As String

    On Error GoTo ErrorHandler

    'gbl_databasename = "GOV_NPI"
    gbl_databasename = "CFD"
    'strDSN = "driver={SQL Server};" & "server=" & "SQL2\grandslam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    '20150715 - made live prior to server migration.
    'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename

    '20150902 - differentiate between Kickoff and KickoffAlt
    'was just:  strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename

    If flgAltKickoff = "Y" Then
        strDSN = "driver={SQL Server};" & "server=" & "SQL2\GrandSlam" & ";" & "uid=" & "sa" & ";" & "pwd=" & "pumpkin" & ";" & "database=" & gbl_databasename
    Else
        '20151204 - Jason moved the databases to BLI-SQL01.  Making the change here, will be live 20151207
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
        '20180221 - changing to BLI-SQL05
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL03\GrandSlam" & ";" & "uid=" & "SA" & ";" & "pwd=" & "Base1load" & ";" & "database=" & gbl_databasename
        '20241029 - updated server to BLI-SDC-SQL05
        strDSN = "driver={SQL Server};" & "server=" & "BLI-SDC-SQL05\GrandSlam" & ";" & "uid=" & "SA" & ";" & "pwd=" & "B@seload1" & ";" & "database=" & gbl_databasename
    
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    End If
    
    npConn.ConnectionString = strDSN
    npConn.CommandTimeout = 3000
    npConn.ConnectionTimeout = 3000
    npConn.Open
    'frmMain.lblTitle = "SureHit Slim 1.70.01 - " & prgDB
ErrorExit:
    Exit Function
ErrorHandler:
    MsgBox ("Unable to establish database connection (" & Err.Description & ")")
    Resume ErrorExit
End Function
Function Grandslam_DMX_Conn()
    Dim gbl_databasename As String
    Dim strDSN As String

    On Error GoTo ErrorHandler

    'gbl_databasename = "GOV_NPI"
    gbl_databasename = "DMX"
    'strDSN = "driver={SQL Server};" & "server=" & "SQL2\grandslam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    '20150715 - made live prior to server migration.
    'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename

    '20150902 - differentiate between Kickoff and KickoffAlt
    'was just:  strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename

    If flgAltKickoff = "Y" Then
        strDSN = "driver={SQL Server};" & "server=" & "SQL2\GrandSlam" & ";" & "uid=" & "sa" & ";" & "pwd=" & "pumpkin" & ";" & "database=" & gbl_databasename
    Else
        '20151204 - Jason moved the databases to BLI-SQL01.  Making the change here, will be live 20151207
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
        '20180221 - changing to BLI-SQL05
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL03\GrandSlam" & ";" & "uid=" & "SA" & ";" & "pwd=" & "Base1load" & ";" & "database=" & gbl_databasename
        '20241029 - updated server to BLI-SDC-SQL05
        strDSN = "driver={SQL Server};" & "server=" & "BLI-SDC-SQL05\GrandSlam" & ";" & "uid=" & "SA" & ";" & "pwd=" & "B@seload1" & ";" & "database=" & gbl_databasename
    
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    End If
    
    npConn.ConnectionString = strDSN
    npConn.CommandTimeout = 3000
    npConn.ConnectionTimeout = 3000
    npConn.Open
    'frmMain.lblTitle = "SureHit Slim 1.70.01 - " & prgDB
ErrorExit:
    Exit Function
ErrorHandler:
    MsgBox ("Unable to establish database connection (" & Err.Description & ")")
    Resume ErrorExit
End Function
Function PSEBOG_Conn()
    Dim gbl_databasename As String
    Dim strDSN As String

    On Error GoTo ErrorHandler

    'gbl_databasename = "GOV_NPI"
    gbl_databasename = "BOG"
    'strDSN = "driver={SQL Server};" & "server=" & "SQL2\grandslam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    '20150715 - made live prior to server migration.
    'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    
    '20150902 - differentiate between Kickoff and KickoffAlt
    'was just:  strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename

    If flgAltKickoff = "Y" Then
        strDSN = "driver={SQL Server};" & "server=" & "SQL2\GrandSlam" & ";" & "uid=" & "sa" & ";" & "pwd=" & "pumpkin" & ";" & "database=" & gbl_databasename
    Else
        '20151204 - Jason moved the databases to BLI-SQL01.  Making the change here, will be live 20151207
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
        '20180221 - changing to BLI-SQL05
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL03\GrandSlam" & ";" & "uid=" & "SA" & ";" & "pwd=" & "Base1load" & ";" & "database=" & gbl_databasename
        '20241029 - updated server to BLI-SDC-SQL05
        strDSN = "driver={SQL Server};" & "server=" & "BLI-SDC-SQL05\GrandSlam" & ";" & "uid=" & "SA" & ";" & "pwd=" & "B@seload1" & ";" & "database=" & gbl_databasename
    
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    End If
    
    npConn.ConnectionString = strDSN
    npConn.CommandTimeout = 3000
    npConn.ConnectionTimeout = 3000
    npConn.Open
    'frmMain.lblTitle = "SureHit Slim 1.70.01 - " & prgDB
ErrorExit:
    Exit Function
ErrorHandler:
    MsgBox ("Unable to establish database connection (" & Err.Description & ")")
    Resume ErrorExit
End Function

Function PKN_POS_Conn_CVH()
    Dim gbl_databasename As String
    Dim strDSN As String

    On Error GoTo ErrorHandler

    'gbl_databasename = "GOV_NPI"
    gbl_databasename = "CVH"
    'strDSN = "driver={SQL Server};" & "server=" & "SQL2\grandslam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    '20150715 - made live prior to server migration.
    'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    
    '20150902 - differentiate between Kickoff and KickoffAlt
    'was just:  strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename

    If flgAltKickoff = "Y" Then
        strDSN = "driver={SQL Server};" & "server=" & "SQL2\GrandSlam" & ";" & "uid=" & "sa" & ";" & "pwd=" & "pumpkin" & ";" & "database=" & gbl_databasename
    Else
        '20151204 - Jason moved the databases to BLI-SQL01.  Making the change here, will be live 20151207
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
        '20180221 - changing to BLI-SQL05
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL03\GrandSlam" & ";" & "uid=" & "SA" & ";" & "pwd=" & "Base1load" & ";" & "database=" & gbl_databasename
        '20241029 - updated server to BLI-SDC-SQL05
        strDSN = "driver={SQL Server};" & "server=" & "BLI-SDC-SQL05\GrandSlam" & ";" & "uid=" & "SA" & ";" & "pwd=" & "B@seload1" & ";" & "database=" & gbl_databasename
    
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    End If
    
    
    npConn.ConnectionString = strDSN
    npConn.CommandTimeout = 3000
    npConn.ConnectionTimeout = 3000
    npConn.Open
    'frmMain.lblTitle = "SureHit Slim 1.70.01 - " & prgDB
ErrorExit:
    Exit Function
ErrorHandler:
    MsgBox ("Unable to establish database connection (" & Err.Description & ")")
    Resume ErrorExit
End Function
Function PKN_POS_Conn_HOW()
    Dim gbl_databasename As String
    Dim strDSN As String

    On Error GoTo ErrorHandler

    'gbl_databasename = "GOV_NPI"
    gbl_databasename = "HOW"
    'strDSN = "driver={SQL Server};" & "server=" & "SQL2\grandslam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    '20150715 - made live prior to server migration.
    'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    
    '20150902 - differentiate between Kickoff and KickoffAlt
    'was just:  strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename

    If flgAltKickoff = "Y" Then
        strDSN = "driver={SQL Server};" & "server=" & "SQL2\GrandSlam" & ";" & "uid=" & "sa" & ";" & "pwd=" & "pumpkin" & ";" & "database=" & gbl_databasename
    Else
        '20151204 - Jason moved the databases to BLI-SQL01.  Making the change here, will be live 20151207
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
        '20180221 - changing to BLI-SQL05
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL03\GrandSlam" & ";" & "uid=" & "SA" & ";" & "pwd=" & "Base1load" & ";" & "database=" & gbl_databasename
        '20241029 - updated server to BLI-SDC-SQL05
        strDSN = "driver={SQL Server};" & "server=" & "BLI-SDC-SQL05\GrandSlam" & ";" & "uid=" & "SA" & ";" & "pwd=" & "B@seload1" & ";" & "database=" & gbl_databasename
    
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    End If
    
    npConn.ConnectionString = strDSN
    npConn.CommandTimeout = 3000
    npConn.ConnectionTimeout = 3000
    npConn.Open
    'frmMain.lblTitle = "SureHit Slim 1.70.01 - " & prgDB
ErrorExit:
    Exit Function
ErrorHandler:
    MsgBox ("Unable to establish database connection (" & Err.Description & ")")
    Resume ErrorExit
End Function
Function PKN_POS_Conn_NCH()
    Dim gbl_databasename As String
    Dim strDSN As String

    On Error GoTo ErrorHandler

    'gbl_databasename = "GOV_NPI"
    gbl_databasename = "NCH"
    'strDSN = "driver={SQL Server};" & "server=" & "SQL2\grandslam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    '20150715 - made live prior to server migration.
    'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename

    '20150902 - differentiate between Kickoff and KickoffAlt
    'was just:  strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename

    If flgAltKickoff = "Y" Then
        strDSN = "driver={SQL Server};" & "server=" & "SQL2\GrandSlam" & ";" & "uid=" & "sa" & ";" & "pwd=" & "pumpkin" & ";" & "database=" & gbl_databasename
    Else
        '20151204 - Jason moved the databases to BLI-SQL01.  Making the change here, will be live 20151207
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
        '20180221 - changing to BLI-SQL05
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL03\GrandSlam" & ";" & "uid=" & "SA" & ";" & "pwd=" & "Base1load" & ";" & "database=" & gbl_databasename
        '20241029 - updated server to BLI-SDC-SQL05
        strDSN = "driver={SQL Server};" & "server=" & "BLI-SDC-SQL05\GrandSlam" & ";" & "uid=" & "SA" & ";" & "pwd=" & "B@seload1" & ";" & "database=" & gbl_databasename
    
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    End If
    
    
    npConn.ConnectionString = strDSN
    npConn.CommandTimeout = 3000
    npConn.ConnectionTimeout = 3000
    npConn.Open
    'frmMain.lblTitle = "SureHit Slim 1.70.01 - " & prgDB
ErrorExit:
    Exit Function
ErrorHandler:
    MsgBox ("Unable to establish database connection (" & Err.Description & ")")
    Resume ErrorExit
End Function
Function PKN_POS_Conn_QCH()
    Dim gbl_databasename As String
    Dim strDSN As String

    On Error GoTo ErrorHandler

    'gbl_databasename = "GOV_NPI"
    gbl_databasename = "QCH"
    'strDSN = "driver={SQL Server};" & "server=" & "SQL2\grandslam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    '20150715 - made live prior to server migration.
    'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    
    '20150902 - differentiate between Kickoff and KickoffAlt
    'was just:  strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename

    If flgAltKickoff = "Y" Then
        strDSN = "driver={SQL Server};" & "server=" & "SQL2\GrandSlam" & ";" & "uid=" & "sa" & ";" & "pwd=" & "pumpkin" & ";" & "database=" & gbl_databasename
    Else
        '20151204 - Jason moved the databases to BLI-SQL01.  Making the change here, will be live 20151207
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
        '20180221 - changing to BLI-SQL05
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL03\GrandSlam" & ";" & "uid=" & "SA" & ";" & "pwd=" & "Base1load" & ";" & "database=" & gbl_databasename
        '20241029 - updated server to BLI-SDC-SQL05
        strDSN = "driver={SQL Server};" & "server=" & "BLI-SDC-SQL05\GrandSlam" & ";" & "uid=" & "SA" & ";" & "pwd=" & "B@seload1" & ";" & "database=" & gbl_databasename
    
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    End If
    
    
    npConn.ConnectionString = strDSN
    npConn.CommandTimeout = 3000
    npConn.ConnectionTimeout = 3000
    npConn.Open
    'frmMain.lblTitle = "SureHit Slim 1.70.01 - " & prgDB
ErrorExit:
    Exit Function
ErrorHandler:
    MsgBox ("Unable to establish database connection (" & Err.Description & ")")
    Resume ErrorExit
End Function
Function PKN_POS_Conn_EICH()
    Dim gbl_databasename As String
    Dim strDSN As String
   
    On Error GoTo ErrorHandler
    
    'gbl_databasename = "GOV_NPI"
    gbl_databasename = "ECH"
    'strDSN = "driver={SQL Server};" & "server=" & "SQL2\grandslam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    '20150715 - made live prior to server migration.
    'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    
    '20150902 - differentiate between Kickoff and KickoffAlt
    'was just:  strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename

    If flgAltKickoff = "Y" Then
        strDSN = "driver={SQL Server};" & "server=" & "SQL2\GrandSlam" & ";" & "uid=" & "sa" & ";" & "pwd=" & "pumpkin" & ";" & "database=" & gbl_databasename
    Else
        '20151204 - Jason moved the databases to BLI-SQL01.  Making the change here, will be live 20151207
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
        '20180221 - changing to BLI-SQL05
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL03\GrandSlam" & ";" & "uid=" & "SA" & ";" & "pwd=" & "Base1load" & ";" & "database=" & gbl_databasename
        '20241029 - updated server to BLI-SDC-SQL05
        strDSN = "driver={SQL Server};" & "server=" & "BLI-SDC-SQL05\GrandSlam" & ";" & "uid=" & "SA" & ";" & "pwd=" & "B@seload1" & ";" & "database=" & gbl_databasename
    
        'strDSN = "driver={SQL Server};" & "server=" & "BLI-SQL01\GrandSlam" & ";" & "uid=" & prgUser & ";" & "pwd=" & prgPass & ";" & "database=" & gbl_databasename
    End If
    
    
    npConn.ConnectionString = strDSN
    npConn.CommandTimeout = 3000
    npConn.ConnectionTimeout = 3000
    npConn.Open
    'frmMain.lblTitle = "SureHit Slim 1.70.01 - " & prgDB
ErrorExit:
    Exit Function
ErrorHandler:
    MsgBox ("Unable to establish database connection (" & Err.Description & ")")
    Resume ErrorExit
End Function
Function UpdateReporter(myQry As String)
    Dim sendQry As String

    sendQry = "UPDATE Process_Report SET " & myQry & " WHERE in_file='" & inputFile & _
        "' AND client_code='" & STRCLIENT_CODE & "'"
    shConn.Execute (sendQry)
End Function

Function ShowReport()
    Dim fcnt As Integer

    fcnt = 0
    While fcnt < REPORT_cols
        frmReport.lblRptData(fcnt).Caption = "" & rsReport(fcnt)
        fcnt = fcnt + 1
    Wend
    If frmReport.lblRptData(24).Caption <> "" And frmReport.lblRptData(4).Caption <> "" Then
        frmReport.lblRptData(33).Caption = "" & Round(((CInt(frmReport.lblRptData(24).Caption) / CInt(frmReport.lblRptData(4).Caption)) * 100), 0) & "%  output"
    Else
        frmReport.lblRptData(33).Caption = "0 records output"
    End If
End Function





