Attribute VB_Name = "mod_Addr_Validate"
Option Explicit
Dim oBM_CASS_INIT As Object
Dim oBM_CASS As Object
Dim rstClient As New ADODB.Recordset

Dim lnInputOrder As Integer
Dim lnOutputOrder As Integer
Dim lnOpen As Integer
Dim lnClose As Integer
Dim lnExpire As Integer
Dim lcReturn As String
Dim llRemove As Integer

Dim ZP4_Addr1 As String
Dim ZP4_Addr2 As String
Dim ZP4_Leftovers As String
Dim ZP4_City As String
Dim ZP4_State As String
Dim ZP4_Zip As String
Dim ZP4_County As String
Dim ZP4_Error As String
Dim ZP4_ErrMsg As String

Dim strType As String
Dim intCount As Long

Dim fs As New FileSystemObject
Dim objFS
Dim x

Function New_AddrCOM()
    
'Dim myValidator As Object
Dim myAddress As Object
Dim myAddressValue As String
Dim myFacility As Object
Dim passAddress As String
Dim myTestWorld As String
Dim myTestResult As String
Dim retDPV, retErrs, retAddr1, retAddr2, retCity, retState, retZip, retZip4, retCounty, retCountry As String

'Set myValidator = CreateObject("AddressValidationCom.ComAddressValidator")

'myTestWorld = myValidator.HelloWorld()
'Stop
'myTestWorld = myValidator.HelloYourName("Dave")
'Stop
'myTestWorld = myValidator.ValidateOneAddress("498 Lakeshore", "", "Rockhill", "sc", "")
Dim strnewstarttime As String
Dim strNewEndTime As String
Dim strEndStep1time As String

'strnewstarttime = Now

'20210111 - need to determine if this is a single run, like for single Address Correction
If strAddressCorrection = "Y" Then
    '20200111 - new function, should mimic
    'Correct_File_SH_User_Single
    Correct_File_SH_WinBook_Single
Else
'20201223 - making similar calls like we did for BM-Win, #WinBook
        frmMain.txtInput.Visible = True
        Correct_File_SH_WinBook
        'Define_IO_SH
'strEndStep1time = Now
        Correct_File_SH_FA_WinBook
        frmMain.txtInput.Visible = False
End If

retDPV = myValidator.DpvConfirm
retErrs = myValidator.Errors
retAddr1 = myValidator.Addr_1
retAddr2 = myValidator.Addr_2
retCity = myValidator.city
retState = myValidator.State
retZip = myValidator.Zip
retZip4 = myValidator.Zip4
retCounty = myValidator.County
retCountry = myValidator.County

'strNewEndTime = Now

'Stop



End Function
Function Correct_File_SH_WinBook()
    Dim i As Integer
    For i = 1 To 4
        Select Case i
            Case 1  ' 1 and 2 Together
                Correct_File_SH_Addr1_2_WinBook
'20201231 - we should only have to do the first run since WinBook does 7 steps
'            Case 2  ' 1 Only
'                Correct_File_SH_Addr1_WinBook
'            Case 3  ' 2 and 1 Together
'                Correct_File_SH_Addr2_1_WinBook
'            Case 4  ' 1 and 2 Seperate
'                'lnInputOrder = oBM_CASS.InputOrder("Address" + Chr(9) + "Alternate Address" + Chr(9) + "City" + Chr(9) + "State" + Chr(9) + "Zip")
'                Correct_File_SH_Alternate_WinBook
        End Select
    Next

End Function
Function Correct_File_SH_Addr1_2_WinBook()
    If rstClient.State = adStateOpen Then rstClient.Close
    'Public myAddress As String
    '20201228 - changed to remove the 'N' :  WHERE ZP4_DPVConfirm IS NULL OR ZP4_DPVConfirm NOT IN( 'D','N','S','Y')"
    rstClient.Open "SELECT [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], " & _
        "ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_Leftovers, ZP4_Errors, ZP4_DPVConfirm, BLI_key " & _
        "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
        "WHERE ZP4_DPVConfirm IS NULL OR ZP4_DPVConfirm NOT IN( 'D','S','Y') and [85_addr1] <> '' ", shConn, adOpenDynamic, adLockOptimistic
    Do Until rstClient.EOF
    '20150225
    'ZP4_Addr1 = Trim(Left(lcReturn, InStr(1, lcReturn, Chr(9)) - 1))
    
    'myAddress = myValidator.ValidateOneAddress("498 Lakeshore", "", "Rockhill", "sc", "")
    'myAddress = myValidator.ValidateOneAddress(rstClient![85_addr1] & " " & rstClient![85_addr2], "", rstClient![85_City], rstClient![85_State], rstClient![85_Zip])
    
    'myAddress = myValidator.ValidateOneAddress(rstClient![85_addr1], rstClient![85_addr2], rstClient![85_City], rstClient![85_State], rstClient![85_Zip])
    '20210105 - mmyers wants me to do it with ValidateOneAddressDirect()
    'If Left(rstClient![85_addr1], 6) = "PO BOX" And rstClient![85_addr2] <> "" Then
    If Left(rstClient![85_addr1], 6) = "PO BOX" Then
    'myAddress = myValidator.ValidateOneAddressDirect(rstClient![85_addr1], "", rstClient![85_City], rstClient![85_State], rstClient![85_Zip])
    '20230619 - we are going to send both addresses
    myAddress = myValidator.ValidateOneAddress(rstClient![85_addr1], rstClient![85_addr2], rstClient![85_City], rstClient![85_State], rstClient![85_Zip])
    ElseIf Left(rstClient![85_addr2], 6) = "PO BOX" Or Left(rstClient![85_addr1], 4) = "UNIT" Then
    'if A2 has PO BOX, we want to send that first.
    myAddress = myValidator.ValidateOneAddress(rstClient![85_addr2], rstClient![85_addr1], rstClient![85_City], rstClient![85_State], rstClient![85_Zip])
    '20230619 - end added ElseIf.
    Else
    'myAddress = myValidator.ValidateOneAddressDirect(rstClient![85_addr1], rstClient![85_addr2], rstClient![85_City], rstClient![85_State], rstClient![85_Zip])
    myAddress = myValidator.ValidateOneAddress(rstClient![85_addr1], rstClient![85_addr2], rstClient![85_City], rstClient![85_State], rstClient![85_Zip])
    End If
        'lcReturn = oBM_CASS.addr_inq(rstClient![85_addr1] & " " & rstClient![85_Addr2] & Chr(9) & _
            rstClient![85_City] & Chr(9) & rstClient![85_State] & Chr(9) & rstClient![85_Zip])
        frmMain.txtInput = myAddress
        DoEvents
        'ParseReturn
        ParseReturn_WinBook
        If ZP4_DPVConfirm = "D" Or ZP4_DPVConfirm = "S" Or ZP4_DPVConfirm = "N" Or ZP4_DPVConfirm = "Y" Then
            Update_Address
        End If
        'If ZP4_Error = "D" Or ZP4_Error = "S" Or ZP4_Error = "N" Or ZP4_Error = "Y" Then
        '    Update_Address
        'End If
        rstClient.MoveNext
    Loop
End Function
Function Correct_File_SH_FA_WinBook()
    Dim i As Integer
    For i = 1 To 4
        Select Case i
            Case 1  ' 1 and 2 Together
                Correct_File_SH_Addr1_2_FA_WinBook
'20201231 - we should only have to do the first run since WinBook does 7 steps
'            Case 2  ' 1 Only
'                Correct_File_SH_Addr1_FA_WinBook
'            Case 3  ' 2 and 1 Together
'                Correct_File_SH_Addr2_1_FA_WinBook
'            Case 4  ' 1 and 2 Seperate
'                'lnInputOrder = oBM_CASS.InputOrder("Address" + Chr(9) + "Alternate Address" + Chr(9) + "City" + Chr(9) + "State" + Chr(9) + "Zip")
'                Correct_File_SH_Alternate_FA
        End Select
    Next
End Function

Function Run_ZP4_SH()
    Init_CASS_SH
    Define_IO_SH
    '20180614
    If strAddressCorrection = "Y" Then
        'Correct_File_SH_User
        Correct_File_SH_User_Single
        'Define_IO_SH_User
        Define_IO_SH
    Else
        frmMain.txtInput.Visible = True
        Correct_File_SH
        Define_IO_SH
        Correct_File_SH_FA
        frmMain.txtInput.Visible = False
    End If
    lnClose = oBM_CASS.api_close()
    llRemove = oBM_CASS.api_remove()
    If strAddressCorrection = "Y" Then
        'not sure what we've got to do since we have it in our temp table
    Else
        x = ExecuteSP("ZPLeftOver_Client " & "'" & strDB & "'", spErr)
    End If
    'iRet = ExecuteSP("Validate_Address_client " & "'" & strDB & "'", spErr)
End Function

Function Correct_File_SH()
    Dim i As Integer
    For i = 1 To 4
        Select Case i
            Case 1  ' 1 and 2 Together
                Correct_File_SH_Addr1_2
            Case 2  ' 1 Only
                Correct_File_SH_Addr1
            Case 3  ' 2 and 1 Together
                Correct_File_SH_Addr2_1
            Case 4  ' 1 and 2 Seperate
                lnInputOrder = oBM_CASS.InputOrder("Address" + Chr(9) + "Alternate Address" + Chr(9) + "City" + Chr(9) + "State" + Chr(9) + "Zip")
                Correct_File_SH_Alternate
        End Select
    Next

End Function
Function Correct_File_SH_User()
    Dim i As Integer
    For i = 1 To 4
        Select Case i
            Case 1  ' 1 and 2 Together
                Correct_File_SH_Addr1_2_User
            Case 2  ' 1 Only
                'Correct_File_SH_Addr1
            Case 3  ' 2 and 1 Together
                'Correct_File_SH_Addr2_1
            Case 4  ' 1 and 2 Seperate
                'lnInputOrder = oBM_CASS.InputOrder("Address" + Chr(9) + "Alternate Address" + Chr(9) + "City" + Chr(9) + "State" + Chr(9) + "Zip")
                'Correct_File_SH_Alternate
        End Select
    Next

End Function
Function Correct_File_SH_User_Single()
    Dim i As Integer
    For i = 1 To 4
        Select Case i
            Case 1  ' 1 and 2 Together
                Correct_File_SH_Addr1_2_User_Single
            Case 2  ' 1 Only
                'Correct_File_SH_Addr1
            Case 3  ' 2 and 1 Together
                'Correct_File_SH_Addr2_1
            Case 4  ' 1 and 2 Seperate
                'lnInputOrder = oBM_CASS.InputOrder("Address" + Chr(9) + "Alternate Address" + Chr(9) + "City" + Chr(9) + "State" + Chr(9) + "Zip")
                'Correct_File_SH_Alternate
        End Select
    Next

End Function
Function Correct_File_SH_WinBook_Single()
    Dim i As Integer
    For i = 1 To 4
        Select Case i
            Case 1  ' 1 and 2 Together
                '20210111 - new function, should mimic
                'Correct_File_SH_Addr1_2_User_Single
                Correct_File_SH_Addr1_2_WinBook_Single
            Case 2  ' 1 Only
                'Correct_File_SH_Addr1
            Case 3  ' 2 and 1 Together
                'Correct_File_SH_Addr2_1
            Case 4  ' 1 and 2 Seperate
                'lnInputOrder = oBM_CASS.InputOrder("Address" + Chr(9) + "Alternate Address" + Chr(9) + "City" + Chr(9) + "State" + Chr(9) + "Zip")
                'Correct_File_SH_Alternate
        End Select
    Next

End Function

Function Correct_File_SH_FA()
    Dim i As Integer
    For i = 1 To 4
        Select Case i
            Case 1  ' 1 and 2 Together
                Correct_File_SH_Addr1_2_FA
            Case 2  ' 1 Only
                Correct_File_SH_Addr1_FA
            Case 3  ' 2 and 1 Together
                Correct_File_SH_Addr2_1_FA
            Case 4  ' 1 and 2 Seperate
                lnInputOrder = oBM_CASS.InputOrder("Address" + Chr(9) + "Alternate Address" + Chr(9) + "City" + Chr(9) + "State" + Chr(9) + "Zip")
                Correct_File_SH_Alternate_FA
        End Select
    Next
End Function

Function Correct_File_SH_Addr1_2()
    If rstClient.State = adStateOpen Then rstClient.Close
    rstClient.Open "SELECT [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], " & _
        "ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_Leftovers, ZP4_Errors, ZP4_DPVConfirm, BLI_key " & _
        "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
        "WHERE ZP4_DPVConfirm IS NULL OR ZP4_DPVConfirm NOT IN( 'D','N','S','Y')", shConn, adOpenDynamic, adLockOptimistic
    Do Until rstClient.EOF
    '20150225
    'ZP4_Addr1 = Trim(Left(lcReturn, InStr(1, lcReturn, Chr(9)) - 1))
    
        lcReturn = oBM_CASS.addr_inq(rstClient![85_addr1] & " " & rstClient![85_addr2] & Chr(9) & _
            rstClient![85_City] & Chr(9) & rstClient![85_State] & Chr(9) & rstClient![85_Zip])
        frmMain.txtInput = lcReturn
        DoEvents
        ParseReturn
        If ZP4_Error = "D" Or ZP4_Error = "S" Or ZP4_Error = "N" Or ZP4_Error = "Y" Then
            Update_Address
        End If
        rstClient.MoveNext
    Loop
End Function
Function Correct_File_SH_Addr1_2_User()
    If rstClient.State = adStateOpen Then rstClient.Close
    'rstClient.Open "SELECT [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], " & _
        "ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_Leftovers, ZP4_Errors, ZP4_DPVConfirm, BLI_key " & _
        "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
        "WHERE ZP4_DPVConfirm IS NULL OR ZP4_DPVConfirm NOT IN( 'D','N','S','Y')", shConn, adOpenDynamic, adLockOptimistic
    rstClient.Open "SELECT [Addr1_in], [Addr2_in], [City_in], [State_in], [Zip_in], " & _
        "ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, [ZP4_County], ZP4_Leftovers, ZP4_Errors, ZP4_DPVConfirm, POS " & _
        "FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified ", shConn, adOpenDynamic, adLockOptimistic
        
    Do Until rstClient.EOF
    '20150225
    'ZP4_Addr1 = Trim(Left(lcReturn, InStr(1, lcReturn, Chr(9)) - 1))
    
        'lcReturn = oBM_CASS.addr_inq(rstClient![85_addr1] & " " & rstClient![85_Addr2] & Chr(9) & _
            rstClient![85_City] & Chr(9) & rstClient![85_State] & Chr(9) & rstClient![85_Zip])
        'frmMain.txtInput = lcReturn
        lcReturn = oBM_CASS.addr_inq(rstClient![Addr1_in] & " " & rstClient![Addr2_in] & Chr(9) & _
            rstClient![City_in] & Chr(9) & rstClient![State_in] & Chr(9) & rstClient![Zip_in])
        
        DoEvents
        ParseReturn
        If ZP4_Error = "D" Or ZP4_Error = "S" Or ZP4_Error = "N" Or ZP4_Error = "Y" Then
            Update_Address
        End If
        rstClient.MoveNext
    Loop
End Function
Function Correct_File_SH_Addr1_2_User_Single()
    If rstClient.State = adStateOpen Then rstClient.Close
    'rstClient.Open "SELECT [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], " & _
        "ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_Leftovers, ZP4_Errors, ZP4_DPVConfirm, BLI_key " & _
        "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
        "WHERE ZP4_DPVConfirm IS NULL OR ZP4_DPVConfirm NOT IN( 'D','N','S','Y')", shConn, adOpenDynamic, adLockOptimistic
    rstClient.Open "SELECT [Addr1_in], [Addr2_in], [City_in], [State_in], [Zip_in], " & _
        "ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, [ZP4_County], ZP4_Leftovers, ZP4_Errors, ZP4_DPVConfirm " & _
        "FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified_Single ", shConn, adOpenDynamic, adLockOptimistic
        
    Do Until rstClient.EOF
    '20150225
    'ZP4_Addr1 = Trim(Left(lcReturn, InStr(1, lcReturn, Chr(9)) - 1))
    
        'lcReturn = oBM_CASS.addr_inq(rstClient![85_addr1] & " " & rstClient![85_Addr2] & Chr(9) & _
            rstClient![85_City] & Chr(9) & rstClient![85_State] & Chr(9) & rstClient![85_Zip])
        'frmMain.txtInput = lcReturn
        lcReturn = oBM_CASS.addr_inq(rstClient![Addr1_in] & " " & rstClient![Addr2_in] & Chr(9) & _
            rstClient![City_in] & Chr(9) & rstClient![State_in] & Chr(9) & rstClient![Zip_in])
        
        DoEvents
        ParseReturn
        If ZP4_Error = "D" Or ZP4_Error = "S" Or ZP4_Error = "N" Or ZP4_Error = "Y" Then
            Update_Address
        '20181010 - we are going to set the returns to blank
        Else
        shConn.Execute "UPDATE " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified_Single " & _
        "SET ZP4_Addr1 = '" & ZP4_Addr1 & "', " & _
        "ZP4_City= '" & Left(ZP4_City, 25) & "', " & _
        "ZP4_State = '" & ZP4_State & "', " & _
        "ZP4_Zip = '" & Left(ZP4_Zip, 5) & "', " & _
        "ZP4_Zip4 = '" & ZP4_Zip4 & "', " & _
        "ZP4_Leftovers = '" & ZP4_Leftovers & "', " & _
        "ZP4_Errors = '" & ZP4_ErrMsg & "', " & _
        "ZP4_County = '" & Left(ZP4_County, 20) & "', " & _
        "ZP4_DPVConfirm = '" & ZP4_Error & "' " & _
        " "
        End If
        rstClient.MoveNext
    Loop
End Function
Function Correct_File_SH_Addr1_2_WinBook_Single()
    If rstClient.State = adStateOpen Then rstClient.Close
    'rstClient.Open "SELECT [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], " & _
        "ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_Leftovers, ZP4_Errors, ZP4_DPVConfirm, BLI_key " & _
        "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
        "WHERE ZP4_DPVConfirm IS NULL OR ZP4_DPVConfirm NOT IN( 'D','N','S','Y')", shConn, adOpenDynamic, adLockOptimistic
    rstClient.Open "SELECT [Addr1_in], [Addr2_in], [City_in], [State_in], [Zip_in], " & _
        "ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, [ZP4_County], ZP4_Leftovers, ZP4_Errors, ZP4_DPVConfirm " & _
        "FROM " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified_Single ", shConn, adOpenDynamic, adLockOptimistic
        
    Do Until rstClient.EOF
    '20150225
    'ZP4_Addr1 = Trim(Left(lcReturn, InStr(1, lcReturn, Chr(9)) - 1))
    
        'lcReturn = oBM_CASS.addr_inq(rstClient![85_addr1] & " " & rstClient![85_Addr2] & Chr(9) & _
            rstClient![85_City] & Chr(9) & rstClient![85_State] & Chr(9) & rstClient![85_Zip])
        'frmMain.txtInput = lcReturn
        'lcReturn = oBM_CASS.addr_inq(rstClient![Addr1_in] & " " & rstClient![Addr2_In] & Chr(9) & _
            rstClient![City_In] & Chr(9) & rstClient![State_In] & Chr(9) & rstClient![Zip_In])
        myAddress = myValidator.ValidateOneAddress(rstClient![Addr1_in], rstClient![Addr2_in], rstClient![City_in], rstClient![State_in], rstClient![Zip_in])
    
        DoEvents
        'ParseReturn
        ParseReturn_WinBook
        If ZP4_DPVConfirm = "D" Or ZP4_DPVConfirm = "S" Or ZP4_DPVConfirm = "N" Or ZP4_DPVConfirm = "Y" Then
            Update_Address
        '20181010 - we are going to set the returns to blank
        Else
        shConn.Execute "UPDATE " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified_Single " & _
        "SET ZP4_Addr1 = '" & ZP4_Addr1 & "', " & _
        "ZP4_City= '" & Left(ZP4_City, 25) & "', " & _
        "ZP4_State = '" & ZP4_State & "', " & _
        "ZP4_Zip = '" & Left(ZP4_Zip, 5) & "', " & _
        "ZP4_Zip4 = '" & ZP4_Zip4 & "', " & _
        "ZP4_Leftovers = '" & ZP4_Leftovers & "', " & _
        "ZP4_Errors = '" & ZP4_ErrMsg & "', " & _
        "ZP4_County = '" & Left(Replace(ZP4_County, "'", ""), 20) & "', " & _
        "ZP4_DPVConfirm = '" & ZP4_DPVConfirm & "' " & _
        " "
        End If
        rstClient.MoveNext
    Loop
End Function

Function Correct_File_SH_Addr1_2_FA_WinBook()
    If rstClient.State = adStateOpen Then rstClient.Close
    rstClient.Open "SELECT [FA_Addr1], [FA_Addr2], [FA_City], [FA_State], [FA_Zip], " & _
        "ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_Leftovers_FA, ZP4_Errors_FA, ZP4_DPVConfirm_FA, BLI_key " & _
        "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
        "WHERE ZP4_DPVConfirm_FA IS NULL OR ZP4_DPVConfirm_FA NOT IN( 'D','S','Y') and [FA_addr1] <> '' ", shConn, adOpenDynamic, adLockOptimistic
    Do Until rstClient.EOF
    'myAddress = myValidator.ValidateOneAddress(rstClient![FA_addr1] & " " & rstClient![FA_addr2], "", rstClient![FA_City], rstClient![FA_State], rstClient![FA_Zip])
    
    'myAddress = myValidator.ValidateOneAddress(rstClient![FA_addr1], rstClient![FA_addr2], rstClient![FA_City], rstClient![FA_State], rstClient![FA_Zip])
    '20210105 - mmyers wants me to do it with ValidateOneAddressDirect()
    'If Left(rstClient![FA_addr1], 6) = "PO BOX" And rstClient![FA_addr2] <> "" Then
    If Left(rstClient![FA_addr1], 6) = "PO BOX" Then
    'myAddress = myValidator.ValidateOneAddressDirect(rstClient![FA_addr1], "", rstClient![FA_City], rstClient![FA_State], rstClient![FA_Zip])
    'myAddress = myValidator.ValidateOneAddress(rstClient![FA_addr1], "", rstClient![FA_City], rstClient![FA_State], rstClient![FA_Zip])
    'Else
        '20230619 - we are going to send both addresses
    myAddress = myValidator.ValidateOneAddress(rstClient![FA_addr1], rstClient![FA_addr2], rstClient![FA_City], rstClient![FA_State], rstClient![FA_Zip])
    ElseIf Left(rstClient![FA_addr2], 6) = "PO BOX" Or Left(rstClient![FA_addr1], 4) = "UNIT" Then
    'if A2 has PO BOX, we want to send that first.
    myAddress = myValidator.ValidateOneAddress(rstClient![FA_addr2], rstClient![FA_addr1], rstClient![FA_City], rstClient![FA_State], rstClient![FA_Zip])
    '20230619 - end added ElseIf.
    Else
    'myAddress = myValidator.ValidateOneAddressDirect(rstClient![FA_addr1], rstClient![FA_addr2], rstClient![FA_City], rstClient![FA_State], rstClient![FA_Zip])
    myAddress = myValidator.ValidateOneAddress(rstClient![FA_addr1], rstClient![FA_addr2], rstClient![FA_City], rstClient![FA_State], rstClient![FA_Zip])
    End If
        'lcReturn = oBM_CASS.addr_inq(rstClient![FA_Addr1] & " " & rstClient![FA_Addr2] & Chr(9) & _
            rstClient![FA_City] & Chr(9) & rstClient![FA_State] & Chr(9) & rstClient![FA_Zip])
        frmMain.txtInput = myAddress
        DoEvents
        'ParseReturn
        ParseReturn_WinBook_FA
        'If ZP4_Error = "D" Or ZP4_Error = "S" Or ZP4_Error = "N" Or ZP4_Error = "Y" Then
        If ZP4_DPVConfirm = "D" Or ZP4_DPVConfirm = "S" Or ZP4_DPVConfirm = "N" Or ZP4_DPVConfirm = "Y" Then
            Update_Address_FA
        End If
        rstClient.MoveNext
    Loop
End Function
Function Correct_File_SH_Addr1_2_FA()
    If rstClient.State = adStateOpen Then rstClient.Close
    rstClient.Open "SELECT [FA_Addr1], [FA_Addr2], [FA_City], [FA_State], [FA_Zip], " & _
        "ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_Leftovers_FA, ZP4_Errors_FA, ZP4_DPVConfirm_FA, BLI_key " & _
        "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
        "WHERE ZP4_DPVConfirm_FA IS NULL OR ZP4_DPVConfirm_FA NOT IN( 'D','N','S','Y')", shConn, adOpenDynamic, adLockOptimistic
    Do Until rstClient.EOF
        lcReturn = oBM_CASS.addr_inq(rstClient![FA_addr1] & " " & rstClient![FA_addr2] & Chr(9) & _
            rstClient![FA_City] & Chr(9) & rstClient![FA_State] & Chr(9) & rstClient![FA_Zip])
        frmMain.txtInput = lcReturn
        DoEvents
        ParseReturn
        If ZP4_Error = "D" Or ZP4_Error = "S" Or ZP4_Error = "N" Or ZP4_Error = "Y" Then
            Update_Address_FA
        End If
        rstClient.MoveNext
    Loop
End Function

Function Correct_File_SH_Addr1()
    If rstClient.State = adStateOpen Then rstClient.Close
    rstClient.Open "SELECT [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], " & _
        "ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_Leftovers, ZP4_Errors, ZP4_DPVConfirm, BLI_key " & _
        "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
        "WHERE ZP4_DPVConfirm IS NULL OR ZP4_DPVConfirm NOT IN( 'D','N','S','Y')", shConn, adOpenDynamic, adLockOptimistic
    Do Until rstClient.EOF
        lcReturn = oBM_CASS.addr_inq(rstClient![85_addr1] & Chr(9) & _
            rstClient![85_City] & Chr(9) & rstClient![85_State] & Chr(9) & rstClient![85_Zip])
        frmMain.txtInput = lcReturn
        DoEvents
        ParseReturn
        If ZP4_Error = "D" Or ZP4_Error = "S" Or ZP4_Error = "N" Or ZP4_Error = "Y" Then
            Update_Address
        End If
        rstClient.MoveNext
    Loop
End Function
Function Correct_File_SH_Addr1_WinBook()
    If rstClient.State = adStateOpen Then rstClient.Close
    '20201228 - changed to remove the 'N' :  WHERE ZP4_DPVConfirm IS NULL OR ZP4_DPVConfirm NOT IN( 'D','N','S','Y')"
    rstClient.Open "SELECT [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], " & _
        "ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_Leftovers, ZP4_Errors, ZP4_DPVConfirm, BLI_key " & _
        "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
        "WHERE ZP4_DPVConfirm IS NULL OR ZP4_DPVConfirm NOT IN( 'D','S','Y') and [85_addr1] <> '' ", shConn, adOpenDynamic, adLockOptimistic
    Do Until rstClient.EOF
    Dim myAddress As String
    myAddress = myValidator.ValidateOneAddress(rstClient![85_addr1], "", rstClient![85_City], rstClient![85_State], rstClient![85_Zip])
        'lcReturn = oBM_CASS.addr_inq(rstClient![85_addr1] & Chr(9) & _
            rstClient![85_City] & Chr(9) & rstClient![85_State] & Chr(9) & rstClient![85_Zip])
        frmMain.txtInput = myAddress
        DoEvents
        ParseReturn_WinBook
        'If ZP4_Error = "D" Or ZP4_Error = "S" Or ZP4_Error = "N" Or ZP4_Error = "Y" Then
        If ZP4_DPVConfirm = "D" Or ZP4_DPVConfirm = "S" Or ZP4_DPVConfirm = "N" Or ZP4_DPVConfirm = "Y" Then
            Update_Address
        End If
        rstClient.MoveNext
    Loop
End Function

Function Correct_File_SH_Addr1_FA_WinBook()
    If rstClient.State = adStateOpen Then rstClient.Close
    '20201228 - changed to remove the 'N' :  WHERE ZP4_DPVConfirm IS NULL OR ZP4_DPVConfirm_FA NOT IN( 'D','N','S','Y')"
    rstClient.Open "SELECT [FA_Addr1], [FA_Addr2], [FA_City], [FA_State], [FA_Zip], " & _
        "ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_Leftovers_FA, ZP4_Errors_FA, ZP4_DPVConfirm_FA, BLI_key " & _
        "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
        "WHERE ZP4_DPVConfirm_FA IS NULL OR ZP4_DPVConfirm_FA NOT IN( 'D','S','Y') and [FA_addr1] <> '' ", shConn, adOpenDynamic, adLockOptimistic
    Do Until rstClient.EOF
    Dim myAddress As String
    myAddress = myValidator.ValidateOneAddress(rstClient![FA_addr1], "", rstClient![FA_City], rstClient![FA_State], rstClient![FA_Zip])
        'lcReturn = oBM_CASS.addr_inq(rstClient![FA_addr1] & Chr(9) & _
            rstClient![FA_City] & Chr(9) & rstClient![FA_State] & Chr(9) & rstClient![FA_Zip])
        frmMain.txtInput = myAddress
        DoEvents
        ParseReturn_WinBook
        'If ZP4_Error = "D" Or ZP4_Error = "S" Or ZP4_Error = "N" Or ZP4_Error = "Y" Then
        If ZP4_DPVConfirm = "D" Or ZP4_DPVConfirm = "S" Or ZP4_DPVConfirm = "N" Or ZP4_DPVConfirm = "Y" Then
            Update_Address_FA
        End If
        rstClient.MoveNext
    Loop
End Function
Function Correct_File_SH_Addr1_FA()
    If rstClient.State = adStateOpen Then rstClient.Close
    rstClient.Open "SELECT [FA_Addr1], [FA_Addr2], [FA_City], [FA_State], [FA_Zip], " & _
        "ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_Leftovers_FA, ZP4_Errors_FA, ZP4_DPVConfirm_FA, BLI_key " & _
        "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
        "WHERE ZP4_DPVConfirm_FA IS NULL OR ZP4_DPVConfirm_FA NOT IN( 'D','N','S','Y')", shConn, adOpenDynamic, adLockOptimistic
    Do Until rstClient.EOF
        lcReturn = oBM_CASS.addr_inq(rstClient![FA_addr1] & Chr(9) & _
            rstClient![FA_City] & Chr(9) & rstClient![FA_State] & Chr(9) & rstClient![FA_Zip])
        frmMain.txtInput = lcReturn
        DoEvents
        ParseReturn
        If ZP4_Error = "D" Or ZP4_Error = "S" Or ZP4_Error = "N" Or ZP4_Error = "Y" Then
            Update_Address_FA
        End If
        rstClient.MoveNext
    Loop
End Function

Function Correct_File_SH_Addr2_1_WinBook()
    If rstClient.State = adStateOpen Then rstClient.Close
    '20201228 - changed to remove the 'N' :  WHERE ZP4_DPVConfirm IS NULL OR ZP4_DPVConfirm NOT IN( 'D','N','S','Y')"
    rstClient.Open "SELECT [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], " & _
        "ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_Leftovers, ZP4_Errors, ZP4_DPVConfirm, BLI_key " & _
        "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
        "WHERE ZP4_DPVConfirm IS NULL OR ZP4_DPVConfirm NOT IN( 'D','S','Y') and [85_addr1] <> '' " & _
        "and [85_Addr2] is not null and [85_Addr2] not in ('', ' ')", shConn, adOpenDynamic, adLockOptimistic
    Do Until rstClient.EOF
    myAddress = myValidator.ValidateOneAddress(rstClient![85_addr2] & " " & rstClient![85_addr1], "", rstClient![85_City], rstClient![85_State], rstClient![85_Zip])
        'lcReturn = oBM_CASS.addr_inq(rstClient![85_Addr2] & " " & rstClient![85_addr1] & Chr(9) & _
            rstClient![85_City] & Chr(9) & rstClient![85_State] & Chr(9) & rstClient![85_Zip])
        frmMain.txtInput = myAddress
        DoEvents
        ParseReturn_WinBook
        'If ZP4_Error = "D" Or ZP4_Error = "S" Or ZP4_Error = "N" Or ZP4_Error = "Y" Then
        If ZP4_DPVConfirm = "D" Or ZP4_DPVConfirm = "S" Or ZP4_DPVConfirm = "N" Or ZP4_DPVConfirm = "Y" Then
            Update_Address
        End If
        rstClient.MoveNext
    Loop
End Function
Function Correct_File_SH_Addr2_1()
    If rstClient.State = adStateOpen Then rstClient.Close
    rstClient.Open "SELECT [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], " & _
        "ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_Leftovers, ZP4_Errors, ZP4_DPVConfirm, BLI_key " & _
        "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
        "WHERE ZP4_DPVConfirm IS NULL OR ZP4_DPVConfirm NOT IN( 'D','N','S','Y') " & _
        "and [85_Addr2] is not null and [85_Addr2] not in ('', ' ')", shConn, adOpenDynamic, adLockOptimistic
    Do Until rstClient.EOF
        lcReturn = oBM_CASS.addr_inq(rstClient![85_addr2] & " " & rstClient![85_addr1] & Chr(9) & _
            rstClient![85_City] & Chr(9) & rstClient![85_State] & Chr(9) & rstClient![85_Zip])
        frmMain.txtInput = lcReturn
        DoEvents
        ParseReturn
        If ZP4_Error = "D" Or ZP4_Error = "S" Or ZP4_Error = "N" Or ZP4_Error = "Y" Then
            Update_Address
        End If
        rstClient.MoveNext
    Loop
End Function
Function Correct_File_SH_Addr2_1_FA_WinBook()
    If rstClient.State = adStateOpen Then rstClient.Close
    '20201228 - changed to remove the 'N' :  WHERE ZP4_DPVConfirm_FA IS NULL OR ZP4_DPVConfirm_FA NOT IN( 'D','N','S','Y')"
    rstClient.Open "SELECT [FA_Addr1], [FA_Addr2], [FA_City], [FA_State], [FA_Zip], " & _
        "ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_Leftovers_FA, ZP4_Errors_FA, ZP4_DPVConfirm_FA, BLI_key " & _
        "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
        "WHERE ZP4_DPVConfirm_FA IS NULL OR ZP4_DPVConfirm_FA NOT IN( 'D','S','Y')  " & _
        "and [FA_Addr2] is not null and [FA_Addr2] not in ('', ' ')", shConn, adOpenDynamic, adLockOptimistic
    Do Until rstClient.EOF
    myAddress = myValidator.ValidateOneAddress(rstClient![FA_addr2] & " " & rstClient![FA_addr1], "", rstClient![FA_City], rstClient![FA_State], rstClient![FA_Zip])
        'lcReturn = oBM_CASS.addr_inq(rstClient![FA_Addr2] & " " & rstClient![FA_addr1] & Chr(9) & _
            rstClient![FA_City] & Chr(9) & rstClient![FA_State] & Chr(9) & rstClient![FA_Zip])
        frmMain.txtInput = myAddress
        DoEvents
        ParseReturn_WinBook
        If ZP4_Error = "D" Or ZP4_Error = "S" Or ZP4_Error = "N" Or ZP4_Error = "Y" Then
            Update_Address_FA
        End If
        rstClient.MoveNext
    Loop
End Function
Function Correct_File_SH_Addr2_1_FA()
    If rstClient.State = adStateOpen Then rstClient.Close
    rstClient.Open "SELECT [FA_Addr1], [FA_Addr2], [FA_City], [FA_State], [FA_Zip], " & _
        "ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_Leftovers_FA, ZP4_Errors_FA, ZP4_DPVConfirm_FA, BLI_key " & _
        "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
        "WHERE ZP4_DPVConfirm_FA IS NULL OR ZP4_DPVConfirm_FA NOT IN( 'D','N','S','Y') " & _
        "and [FA_Addr2] is not null and [FA_Addr2] not in ('', ' ')", shConn, adOpenDynamic, adLockOptimistic
    Do Until rstClient.EOF
        lcReturn = oBM_CASS.addr_inq(rstClient![FA_addr2] & " " & rstClient![FA_addr1] & Chr(9) & _
            rstClient![FA_City] & Chr(9) & rstClient![FA_State] & Chr(9) & rstClient![FA_Zip])
        frmMain.txtInput = lcReturn
        DoEvents
        ParseReturn
        If ZP4_Error = "D" Or ZP4_Error = "S" Or ZP4_Error = "N" Or ZP4_Error = "Y" Then
            Update_Address_FA
        End If
        rstClient.MoveNext
    Loop
End Function
Function Correct_File_SH_Alternate_WinBook()
    If rstClient.State = adStateOpen Then rstClient.Close
    '20201229 - adjusted to remove the 'N' from the statement:  WHERE ZP4_DPVConfirm IS NULL OR ZP4_DPVConfirm NOT IN( 'D','N','S','Y') "
    rstClient.Open "SELECT [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], " & _
        "ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_Leftovers, ZP4_Errors, ZP4_DPVConfirm, BLI_key " & _
        "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
        "WHERE ZP4_DPVConfirm IS NULL OR ZP4_DPVConfirm NOT IN( 'D','S','Y') and [85_addr1] <> '' " & _
        "and [85_Addr2] is not null and [85_Addr2] not in ('', ' ')", shConn, adOpenDynamic, adLockOptimistic
    Do Until rstClient.EOF
    myAddress = myValidator.ValidateOneAddress(rstClient![85_addr2], "", rstClient![85_City], rstClient![85_State], rstClient![85_Zip])
        'lcReturn = oBM_CASS.addr_inq(rstClient![85_Addr2] & Chr(9) & rstClient![85_addr1] & Chr(9) & _
            rstClient![85_City] & Chr(9) & rstClient![85_State] & Chr(9) & rstClient![85_Zip])
        frmMain.txtInput = myAddress
        DoEvents
        ParseReturn_WinBook
        If ZP4_DPVConfirm = "D" Or ZP4_DPVConfirm = "S" Or ZP4_DPVConfirm = "N" Or ZP4_DPVConfirm = "Y" Then
        'If ZP4_Error = "D" Or ZP4_Error = "S" Or ZP4_Error = "N" Or ZP4_Error = "Y" Then
            Update_Address
        End If
        rstClient.MoveNext
    Loop
End Function

Function Correct_File_SH_Alternate()
    If rstClient.State = adStateOpen Then rstClient.Close
    rstClient.Open "SELECT [85_Addr1], [85_Addr2], [85_City], [85_State], [85_Zip], " & _
        "ZP4_Addr1, ZP4_City, ZP4_State, ZP4_Zip, ZP4_Zip4, ZP4_Leftovers, ZP4_Errors, ZP4_DPVConfirm, BLI_key " & _
        "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
        "WHERE ZP4_DPVConfirm IS NULL OR ZP4_DPVConfirm NOT IN( 'D','N','S','Y') " & _
        "and [85_Addr2] is not null and [85_Addr2] not in ('', ' ')", shConn, adOpenDynamic, adLockOptimistic
    Do Until rstClient.EOF
        lcReturn = oBM_CASS.addr_inq(rstClient![85_addr2] & Chr(9) & rstClient![85_addr1] & Chr(9) & _
            rstClient![85_City] & Chr(9) & rstClient![85_State] & Chr(9) & rstClient![85_Zip])
        frmMain.txtInput = lcReturn
        DoEvents
        ParseReturn
        If ZP4_Error = "D" Or ZP4_Error = "S" Or ZP4_Error = "N" Or ZP4_Error = "Y" Then
            Update_Address
        End If
        rstClient.MoveNext
    Loop
End Function
Function Correct_File_SH_Alternate_FA_WinBook()
    If rstClient.State = adStateOpen Then rstClient.Close
    rstClient.Open "SELECT [FA_Addr1], [FA_Addr2], [FA_City], [FA_State], [FA_Zip], " & _
        "ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_Leftovers_FA, ZP4_Errors_FA, ZP4_DPVConfirm_FA, BLI_key " & _
        "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
        "WHERE ZP4_DPVConfirm_FA IS NULL OR ZP4_DPVConfirm_FA NOT IN( 'D','N','S','Y') " & _
        "and [FA_Addr2] is not null and [FA_Addr2] not in ('', ' ')", shConn, adOpenDynamic, adLockOptimistic
    Do Until rstClient.EOF
    myAddress = myValidator.ValidateOneAddress(rstClient![FA_addr2], "", rstClient![FA_City], rstClient![FA_State], rstClient![FA_Zip])
        'lcReturn = oBM_CASS.addr_inq(rstClient![FA_addr2] & Chr(9) & rstClient![FA_addr1] & Chr(9) & _
            rstClient![FA_City] & Chr(9) & rstClient![FA_State] & Chr(9) & rstClient![FA_Zip])
        frmMain.txtInput = myAddress
        DoEvents
        ParseReturn_WinBook
        If ZP4_DPVConfirm = "D" Or ZP4_DPVConfirm = "S" Or ZP4_DPVConfirm = "N" Or ZP4_DPVConfirm = "Y" Then
        'If ZP4_Error = "D" Or ZP4_Error = "S" Or ZP4_Error = "N" Or ZP4_Error = "Y" Then
            Update_Address_FA
        End If
        rstClient.MoveNext
    Loop
End Function
Function Correct_File_SH_Alternate_FA()
    If rstClient.State = adStateOpen Then rstClient.Close
    rstClient.Open "SELECT [FA_Addr1], [FA_Addr2], [FA_City], [FA_State], [FA_Zip], " & _
        "ZP4_Addr1_FA, ZP4_City_FA, ZP4_State_FA, ZP4_Zip_FA, ZP4_Zip4_FA, ZP4_Leftovers_FA, ZP4_Errors_FA, ZP4_DPVConfirm_FA, BLI_key " & _
        "FROM " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
        "WHERE ZP4_DPVConfirm_FA IS NULL OR ZP4_DPVConfirm_FA NOT IN( 'D','N','S','Y') " & _
        "and [FA_Addr2] is not null and [FA_Addr2] not in ('', ' ')", shConn, adOpenDynamic, adLockOptimistic
    Do Until rstClient.EOF
        lcReturn = oBM_CASS.addr_inq(rstClient![FA_addr2] & Chr(9) & rstClient![FA_addr1] & Chr(9) & _
            rstClient![FA_City] & Chr(9) & rstClient![FA_State] & Chr(9) & rstClient![FA_Zip])
        frmMain.txtInput = lcReturn
        DoEvents
        ParseReturn
        If ZP4_Error = "D" Or ZP4_Error = "S" Or ZP4_Error = "N" Or ZP4_Error = "Y" Then
            Update_Address_FA
        End If
        rstClient.MoveNext
    Loop
End Function

Function Update_Address()
'20140826 - need to make sure that we are removing the apostrophe from any address verification.
ZP4_Addr1 = Replace(ZP4_Addr1, "'", "")
'20230619 - lets do ZP4_Addr2 also
ZP4_Addr2 = Replace(ZP4_Leftovers, "'", "")
ZP4_City = Replace(ZP4_City, "'", "")
ZP4_Leftovers = Replace(ZP4_Leftovers, "'", "")
ZP4_County = Replace(ZP4_County, "'", "")
'20140826 - end removal of apostrophe

            
'20180614
If strAddressCorrection = "Y" Then

'20230620 - "ZP4_Addr2 = '" & ZP4_Addr2 & "'," --> this is called ZP4_Leftovers in the temp table.
'20231207 - added Left(ZP4_Zip4, 4) to make sure we only get 4.
    shConn.Execute "UPDATE " & STRCLIENT_CODE & ".dbo.Temp_Table_Address_Unverified_Single " & _
        "SET ZP4_Addr1 = '" & ZP4_Addr1 & "', " & _
        "ZP4_City= '" & Left(ZP4_City, 25) & "', " & _
        "ZP4_State = '" & ZP4_State & "', " & _
        "ZP4_Zip = '" & Left(ZP4_Zip, 5) & "', " & _
        "ZP4_Zip4 = '" & Left(ZP4_Zip4, 4) & "', " & _
        "ZP4_Leftovers = '" & ZP4_Leftovers & "', " & _
        "ZP4_Errors = '" & ZP4_ErrMsg & "', " & _
        "ZP4_County = '" & Left(ZP4_County, 20) & "', " & _
        "ZP4_DPVConfirm = '" & ZP4_DPVConfirm & "' " & _
        " "
        'WHERE POS = '" & rstClient!POS & "'
Else
    '20180711 - leave it in, it'll give us our fields populated.
    '20180709 - commenting this out since we will do updating from our table
    '20201228 : "ZP4_DPVConfirm = '" & ZP4_Error & "' " changed it to ZP4_DPVConfirm
    '20230619 - added ZP4_Addr2 here, to make sure it gets exported.
    '20231207 - added Left(ZP4_Zip4, 4) to make sure we only get 4.
    shConn.Execute "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
        "SET ZP4_Addr1 = '" & ZP4_Addr1 & "', ZP4_Addr2 = '" & ZP4_Addr2 & "', " & _
        "ZP4_City= '" & Left(ZP4_City, 25) & "', " & _
        "ZP4_State = '" & ZP4_State & "', " & _
        "ZP4_Zip = '" & Left(ZP4_Zip, 5) & "', " & _
        "ZP4_Zip4 = '" & Left(ZP4_Zip4, 4) & "', " & _
        "ZP4_Leftovers = '" & ZP4_Leftovers & "', " & _
        "ZP4_Errors = '" & ZP4_ErrMsg & "', " & _
        "ZP4_County = '" & Left(ZP4_County, 20) & "', " & _
        "ZP4_DPVConfirm = '" & ZP4_DPVConfirm & "' " & _
        "WHERE BLI_Key = '" & rstClient!BLI_Key & "'"
End If
End Function

Function Update_Address_FA()
'20140826 - need to make sure that we are removing the apostrophe from any address verification.
'20240911 - added length restriction
ZP4_Addr1 = Left(Replace(ZP4_Addr1, "'", ""), 80)
'20230619 - lets do ZP4_Addr2 also
'20240911 - added length restriction
ZP4_Addr2 = Left(Replace(ZP4_Leftovers, "'", ""), 50)
'20240911 - added length restriction
ZP4_City = Left(Replace(ZP4_City, "'", ""), 25)
'20240911 - added length restriction
ZP4_Leftovers = Left(Replace(ZP4_Leftovers, "'", ""), 50)
'20240911 - added length restriction
ZP4_County = Left(Replace(ZP4_County, "'", ""), 20)
'20140826 - end removal of apostrophe

'20240911 - added length restrictions
    shConn.Execute "UPDATE " & STRCLIENT_CODE & ".dbo.Inbound_EDI_Providers " & _
        "SET ZP4_Addr1_FA = '" & ZP4_Addr1 & "', " & _
        "ZP4_City_FA = '" & Left(ZP4_City, 25) & "', " & _
        "ZP4_State_FA = '" & ZP4_State & "', " & _
        "ZP4_Zip_FA = '" & Left(ZP4_Zip, 5) & "', " & _
        "ZP4_Zip4_FA = '" & Right(ZP4_Zip4, 4) & "', " & _
        "ZP4_Leftovers_FA = '" & ZP4_Leftovers & "', " & _
        "ZP4_Errors_FA = '" & ZP4_ErrMsg & "', " & _
        "ZP4_County_FA = '" & Left(ZP4_County, 20) & "', " & _
        "ZP4_DPVConfirm_FA = '" & ZP4_DPVConfirm & "' " & _
        "WHERE BLI_Key = '" & rstClient!BLI_Key & "'"
End Function

Function Define_IO_SH()
    lnInputOrder = oBM_CASS.InputOrder("Address" + Chr(9) + "City" + Chr(9) + "State" + Chr(9) + "Zip")
    lnOutputOrder = oBM_CASS.OutputOrder("Address (final)" + Chr(9) + "Address Leftovers" + Chr(9) + _
        "City (final)" + Chr(9) + "State (final)" + Chr(9) + "Zip (final)" + Chr(9) + _
        "County Name" + Chr(9) + "Error Numbers (detailed)" + Chr(9) + "error message")
    Set fs = CreateObject("Scripting.FileSystemObject")
End Function


Function Init_CASS_SH()
'20170404 - this is where we will go once the file has been fixed
CassKickoff:

    Set oBM_CASS = CreateObject("bmc_cass.zip4")
    lnOpen = oBM_CASS.api_open("C:\Program Files\BM_Win\Z4CONFIG.DAT", "Y", "Y", "Y", "N", "Y", oBM_CASS.zip4cycle(), "Y")
    '20150619 - testing for Ashley
    If lnOpen <> 0 Then
        lnOpen = oBM_CASS.api_open("C:\Program Files (x86)\BM_Win\Z4CONFIG.DAT", "Y", "Y", "Y", "N", "Y", oBM_CASS.zip4cycle(), "Y")
    End If
    '20150619 - end test
    If lnOpen = 0 Then
        ' Success
    ElseIf lnOpen = 1 Or lnOpen = 2 Then
    '20170404 - doing our check on ZP4 Failure
    'this check will notify the processor that ZP4 needs to be fixed
    'this check will keep us from having to re-import everything again.
        'x = MsgBox("The import/export of file " & inputFile & " failed.  Whatcha wanna do?  Choose OK to continue to next file and CANCEL to end the program.", vbOKCancel)
        lnOpen = ""
        x = MsgBox("It appears the Address Validation process has failed!" & vbCrLf & vbCrLf & "Please contact BASELoad IT Department.  This will likely be fixed by replacing the ZP4 system file on the server." & vbCrLf & vbCrLf & "Once they give you the go-ahead click OK to resume.", vbOKCancel)
        If x = 1 Then GoTo CassKickoff
        
        lnExpire = oBM_CASS.zip4expire()
        If lnExpire = 1 Then
            MsgBox "Expired Database", vbCritical, "Expired Database"
        Else
            MsgBox "CASS API Not Opened", vbCritical, "API Not Opened"
        End If
        Exit Function
    ElseIf lnOpen = 3 Then
        MsgBox "Expired Database", vbCritical, "Expired Database"
        Exit Function
    ElseIf lnOpen = 4 Then
        MsgBox "API - Not enough parameters"
        Exit Function
    ElseIf lnOpen = 5 Then
        MsgBox "Could not open Z4 Config file"
        Exit Function
    ElseIf lnOpen = 6 Then
        MsgBox "Invalid ELOT Parameters"
        Exit Function
    ElseIf lnOpen = 7 Then
        MsgBox "Invalid Parameter Type"
        Exit Function
    ElseIf lnOpen = 8 Then
        MsgBox "Could Not Find Z4 Congif File"
        Exit Function
    Else
        MsgBox "CASS API Not Opened", vbCritical, "API Not Opened"
        Exit Function
    End If
End Function


Function ParseReturn()
    Dim strTemp As String
    ZP4_Error = " "
    ZP4_ErrMsg = " "
    ZP4_Addr1 = Trim(Left(lcReturn, InStr(1, lcReturn, Chr(9)) - 1))
    strTemp = Mid(lcReturn, InStr(1, lcReturn, Chr(9)) + 1)
    ZP4_Leftovers = Trim(Left(strTemp, InStr(1, strTemp, Chr(9)) - 1))
    strTemp = Mid(strTemp, InStr(1, strTemp, Chr(9)) + 1)
    ZP4_City = Trim(Left(strTemp, InStr(1, strTemp, Chr(9)) - 1))
    strTemp = Mid(strTemp, InStr(1, strTemp, Chr(9)) + 1)
    ZP4_State = Trim(Left(strTemp, InStr(1, strTemp, Chr(9)) - 1))
    strTemp = Mid(strTemp, InStr(1, strTemp, Chr(9)) + 1)
    ZP4_Zip = Trim(Replace(Left(strTemp, InStr(1, strTemp, Chr(9)) - 1), "-", ""))
    If Len(ZP4_Zip) > 5 Then
        ZP4_Zip4 = Mid(ZP4_Zip, 6)
    Else
        ZP4_Zip4 = " "
    End If
    strTemp = Mid(strTemp, InStr(1, strTemp, Chr(9)) + 1)
    ZP4_County = Trim(Left(strTemp, InStr(1, strTemp, Chr(9)) - 1))
    strTemp = Mid(strTemp, InStr(1, strTemp, Chr(9)) + 1)
    If InStr(1, strTemp, "DPV") > 0 Then
        ZP4_Error = Mid(strTemp, InStr(strTemp, "DPV=") + 4, 1)
    ElseIf Left(strTemp, 2) = "31" Then
        ZP4_Error = "Y"
    Else
        ZP4_ErrMsg = Mid(strTemp, InStr(1, strTemp, Chr(9)) + 1)
    End If
    If IsNumeric(ZP4_Leftovers) Then
        ZP4_Addr1 = ZP4_Addr1 & ZP4_Leftovers
        ZP4_Leftovers = ""
    End If
    
    If ZP4_Leftovers <> "" Then
        If (Not (ZP4_Leftovers Like "use *" Or ZP4_Leftovers Like "unit *" Or ZP4_Leftovers Like "tax *" _
            Or ZP4_Leftovers Like "stop *" Or ZP4_Leftovers Like "ste *" Or ZP4_Leftovers Like "slot *" _
            Or ZP4_Leftovers Like "sds *" Or ZP4_Leftovers Like "sdb *" Or ZP4_Leftovers Like "nw*" _
            Or ZP4_Leftovers Like "new *" Or ZP4_Leftovers Like "msc *" Or ZP4_Leftovers Like "mc*" _
            Or ZP4_Leftovers Like "lock*" Or ZP4_Leftovers Like "lb*" Or ZP4_Leftovers Like "file*" Or ZP4_Leftovers Like "lkb*" _
            Or ZP4_Leftovers Like "drwr*" Or ZP4_Leftovers Like "draw*" Or ZP4_Leftovers Like "dpt*" _
            Or ZP4_Leftovers Like "do *" Or ZP4_Leftovers Like "div*" Or ZP4_Leftovers Like "dep*" _
            Or ZP4_Leftovers Like "att*" Or ZP4_Leftovers Like "c o *" Or ZP4_Leftovers Like "c/o *" _
            Or ZP4_Leftovers Like "USE *" Or ZP4_Leftovers Like "UNIT *" Or ZP4_Leftovers Like "TAX *" _
            Or ZP4_Leftovers Like "STOP *" Or ZP4_Leftovers Like "STE *" Or ZP4_Leftovers Like "SLOT *" _
            Or ZP4_Leftovers Like "SDS *" Or ZP4_Leftovers Like "SDB *" Or ZP4_Leftovers Like "NW*" _
            Or ZP4_Leftovers Like "NEW *" Or ZP4_Leftovers Like "MSC *" Or ZP4_Leftovers Like "MC*" _
            Or ZP4_Leftovers Like "LOCK*" Or ZP4_Leftovers Like "LB*" Or ZP4_Leftovers Like "FILE*" Or ZP4_Leftovers Like "LKB*" _
            Or ZP4_Leftovers Like "DRWR*" Or ZP4_Leftovers Like "DRAW*" Or ZP4_Leftovers Like "DPT*" _
            Or ZP4_Leftovers Like "DO *" Or ZP4_Leftovers Like "DIV*" Or ZP4_Leftovers Like "DEP*" _
            Or ZP4_Leftovers Like "ATT*" Or ZP4_Leftovers Like "C O *" Or ZP4_Leftovers Like "C/O *")) _
            And ZP4_Leftovers <> " " Then
                ZP4_Leftovers = " "
        End If
    End If

End Function
Function ParseReturn_WinBook()
    Dim strTemp As String
    '20210129 - adding string
    Dim stringSteInfo
    ZP4_Error = " "
    ZP4_ErrMsg = " "
    ZP4_Addr1 = myValidator.Addr_1
    If strAddressCorrection = "Y" Then
        If Left(rstClient![Addr1_in], 6) = "PO BOX" Then
            ZP4_Leftovers = rstClient![Addr2_in]
        Else
            ZP4_Leftovers = myValidator.Addr_2
        End If
    Else
        '20230620 - making the change to reference our returned data, and not our submitted data.
        'If Left(rstClient![85_addr1], 6) = "PO BOX" Then
        If Left(myValidator.Addr_1, 6) = "PO BOX" Then
            'ZP4_Leftovers = rstClient![85_addr2]
            ZP4_Leftovers = myValidator.Addr_2
        '20230619 - if addr2 is a PO BOX, and Addr1 is not, then pass them back with PO BOX in front.
        'ElseIf Left(rstClient![85_addr2], 6) = "PO BOX" Then
        ElseIf Left(myValidator.Addr_2, 6) = "PO BOX" Then
        ZP4_Addr1 = myValidator.Addr_2
        ZP4_Leftovers = myValidator.Addr_1
        ElseIf Left(myValidator.Addr_1, 4) = "UNIT" Then
        ZP4_Addr1 = myValidator.Addr_2
        ZP4_Leftovers = myValidator.Addr_1
        '20230619 - end addtional PO BOX logic.
        Else
            ZP4_Leftovers = myValidator.Addr_2
        End If
    End If
    '20210126
    
    '20210129 - lets blank a2 STE info if we match it to A1 STE info
    If (ZP4_Addr1 Like "* STE *" Or ZP4_Addr1 Like "* SUITE *") And (ZP4_Leftovers Like "STE *" Or ZP4_Leftovers Like "SUITE *" Or ZP4_Leftovers Like "* STE *" Or ZP4_Leftovers Like "* SUITE *") Then
        stringSteInfo = InStr(1, ZP4_Addr1, " STE ")
        stringSteInfo = Right(ZP4_Addr1, Len(ZP4_Addr1) - stringSteInfo)
        ZP4_Leftovers = Replace(ZP4_Leftovers, stringSteInfo, "")
        ZP4_Leftovers = Replace(ZP4_Leftovers, Replace(stringSteInfo, "STE ", "SUITE "), "")
    End If
    '20210129 - end
    
    '20210129 - lets blank a2 UNIT info if we match it to A1 UNIT info
    If (ZP4_Addr1 Like "* UNIT *" Or ZP4_Addr1 Like "* UNIT *") And (ZP4_Leftovers Like "* UNIT *" Or ZP4_Leftovers Like "UNIT *") Then
        stringSteInfo = InStr(1, ZP4_Addr1, " UNIT ")
        stringSteInfo = Right(ZP4_Addr1, Len(ZP4_Addr1) - stringSteInfo)
        ZP4_Leftovers = Replace(ZP4_Leftovers, stringSteInfo, "")
        ZP4_Leftovers = Replace(ZP4_Leftovers, Replace(stringSteInfo, "UNIT ", "UNIT "), "")
    End If
    '20210129 - end
    
    
    
    ZP4_City = myValidator.city
    ZP4_State = myValidator.State
    ZP4_Zip = myValidator.Zip
    ZP4_Zip4 = myValidator.Zip4
    ZP4_County = myValidator.County

    '20201228 - we are unsure if we will be getting county back from WinBook
    'ZP4_County = ???
    ZP4_Error = myValidator.Errors
    ZP4_DPVConfirm = myValidator.DpvConfirm
    '20201228 - will we get an actual message?
    'ZP4_ErrMsg = Mid(strTemp, InStr(1, strTemp, Chr(9)) + 1)
    ZP4_Error = " "
    ZP4_ErrMsg = " "
    
    'ZP4_DPVConfirm = Trim(Left(myAddress, InStr(1, myAddress, Chr(124)) - 1))
    'strTemp = Mid(myAddress, InStr(1, myAddress, Chr(124)) + 1)
    'ZP4_Error = Trim(Left(strTemp, InStr(1, strTemp, Chr(124)) - 1))
    'strTemp = Mid(strTemp, InStr(1, strTemp, Chr(124)) + 1)
    'ZP4_Addr1 = Trim(Left(strTemp, InStr(1, strTemp, Chr(124)) - 1))
    'strTemp = Mid(strTemp, InStr(1, strTemp, Chr(124)) + 1)
    'ZP4_Leftovers = Trim(Left(strTemp, InStr(1, strTemp, Chr(124)) - 1))
    'strTemp = Mid(strTemp, InStr(1, strTemp, Chr(124)) + 1)
    'ZP4_City = Trim(Left(strTemp, InStr(1, strTemp, Chr(124)) - 1))
    'strTemp = Mid(strTemp, InStr(1, strTemp, Chr(124)) + 1)
    'ZP4_State = Trim(Left(strTemp, InStr(1, strTemp, Chr(124)) - 1))
    'strTemp = Mid(strTemp, InStr(1, strTemp, Chr(124)) + 1)
    'ZP4_Zip = Trim(Replace(Left(strTemp, InStr(1, strTemp, Chr(124)) - 1), "-", ""))
    'strTemp = Mid(strTemp, InStr(1, strTemp, Chr(124)) + 1)
    'ZP4_Zip4 = strTemp
    If Len(ZP4_Zip) > 5 Then
        ZP4_Zip4 = Mid(ZP4_Zip, 6)
    Else
        'ZP4_Zip4 = " "
    End If
    'strTemp = Mid(strTemp, InStr(1, strTemp, Chr(9)) + 1)
    'ZP4_County = Trim(Left(strTemp, InStr(1, strTemp, Chr(9)) - 1))
    'strTemp = Mid(strTemp, InStr(1, strTemp, Chr(9)) + 1)
    'If InStr(1, strTemp, "DPV") > 0 Then
    '    ZP4_Error = Mid(strTemp, InStr(strTemp, "DPV=") + 4, 1)
    'ElseIf Left(strTemp, 2) = "31" Then
    '    ZP4_Error = "Y"
    'Else
    '    ZP4_ErrMsg = Mid(strTemp, InStr(1, strTemp, Chr(9)) + 1)
    'End If
    If IsNumeric(ZP4_Leftovers) Then
        ZP4_Addr1 = ZP4_Addr1 & " " & ZP4_Leftovers
        ZP4_Leftovers = ""
    End If
    'If IsNumeric(ZP4_Leftovers) Then
    '    ZP4_Addr1 = ZP4_Addr1 & ZP4_Leftovers
    '    ZP4_Leftovers = ""
    'End If
    
    'If ZP4_Leftovers <> "" Then
    '    If (Not (ZP4_Leftovers Like "use *" Or ZP4_Leftovers Like "unit *" Or ZP4_Leftovers Like "tax *" _
            Or ZP4_Leftovers Like "stop *" Or ZP4_Leftovers Like "ste *" Or ZP4_Leftovers Like "slot *" _
            Or ZP4_Leftovers Like "sds *" Or ZP4_Leftovers Like "sdb *" Or ZP4_Leftovers Like "nw*" _
            Or ZP4_Leftovers Like "new *" Or ZP4_Leftovers Like "msc *" Or ZP4_Leftovers Like "mc*" _
            Or ZP4_Leftovers Like "lock*" Or ZP4_Leftovers Like "lb*" Or ZP4_Leftovers Like "file*" Or ZP4_Leftovers Like "lkb*" _
            Or ZP4_Leftovers Like "drwr*" Or ZP4_Leftovers Like "draw*" Or ZP4_Leftovers Like "dpt*" _
            Or ZP4_Leftovers Like "do *" Or ZP4_Leftovers Like "div*" Or ZP4_Leftovers Like "dep*" _
            Or ZP4_Leftovers Like "att*" Or ZP4_Leftovers Like "c o *" Or ZP4_Leftovers Like "c/o *" _
            Or ZP4_Leftovers Like "USE *" Or ZP4_Leftovers Like "UNIT *" Or ZP4_Leftovers Like "TAX *" _
            Or ZP4_Leftovers Like "STOP *" Or ZP4_Leftovers Like "STE *" Or ZP4_Leftovers Like "SLOT *" _
            Or ZP4_Leftovers Like "SDS *" Or ZP4_Leftovers Like "SDB *" Or ZP4_Leftovers Like "NW*" _
            Or ZP4_Leftovers Like "NEW *" Or ZP4_Leftovers Like "MSC *" Or ZP4_Leftovers Like "MC*" _
            Or ZP4_Leftovers Like "LOCK*" Or ZP4_Leftovers Like "LB*" Or ZP4_Leftovers Like "FILE*" Or ZP4_Leftovers Like "LKB*" _
            Or ZP4_Leftovers Like "DRWR*" Or ZP4_Leftovers Like "DRAW*" Or ZP4_Leftovers Like "DPT*" _
            Or ZP4_Leftovers Like "DO *" Or ZP4_Leftovers Like "DIV*" Or ZP4_Leftovers Like "DEP*" _
            Or ZP4_Leftovers Like "ATT*" Or ZP4_Leftovers Like "C O *" Or ZP4_Leftovers Like "C/O *")) _
            And ZP4_Leftovers <> " " Then
    '            ZP4_Leftovers = " "
    '    End If
    'End If

End Function
Function ParseReturn_WinBook_FA()
    Dim strTemp As String
    '20210129 - adding string
    Dim stringSteInfo
    ZP4_Error = " "
    ZP4_ErrMsg = " "
    ZP4_Addr1 = myValidator.Addr_1
    '20230620 - making the change to reference our returned data, and not our submitted data.
    'If Left(rstClient![FA_addr1], 6) = "PO BOX" Then
    If Left(myValidator.Addr_1, 6) = "PO BOX" Then
    'ZP4_Leftovers = rstClient![FA_addr2]
    ZP4_Leftovers = myValidator.Addr_2
    '20230619 - if addr2 is a PO BOX, and Addr1 is not, then pass them back with PO BOX in front.
    'ElseIf Left(rstClient![FA_addr2], 6) = "PO BOX" Then
    ElseIf Left(myValidator.Addr_2, 6) = "PO BOX" Then
    ZP4_Addr1 = myValidator.Addr_2
    ZP4_Leftovers = myValidator.Addr_1
    ElseIf Left(myValidator.Addr_1, 4) = "UNIT" Then
    ZP4_Addr1 = myValidator.Addr_2
    ZP4_Leftovers = myValidator.Addr_1
    '20230619 - end addtional PO BOX logic.
    Else
    ZP4_Leftovers = myValidator.Addr_2
    End If
    
    '20210129 - lets blank a2 STE info if we match it to A1 STE info
    If (ZP4_Addr1 Like "* STE *" Or ZP4_Addr1 Like "* SUITE *") And (ZP4_Leftovers Like "STE *" Or ZP4_Leftovers Like "SUITE *" Or ZP4_Leftovers Like "* STE *" Or ZP4_Leftovers Like "* SUITE *") Then
        stringSteInfo = InStr(1, ZP4_Addr1, " STE ")
        stringSteInfo = Right(ZP4_Addr1, Len(ZP4_Addr1) - stringSteInfo)
        ZP4_Leftovers = Replace(ZP4_Leftovers, stringSteInfo, "")
        ZP4_Leftovers = Replace(ZP4_Leftovers, Replace(stringSteInfo, "STE ", "SUITE "), "")
    End If
    '20210129 - end
    
    '20210129 - lets blank a2 UNIT info if we match it to A1 UNIT info
    If (ZP4_Addr1 Like "* UNIT *" Or ZP4_Addr1 Like "* UNIT *") And (ZP4_Leftovers Like "* UNIT *" Or ZP4_Leftovers Like "UNIT *") Then
        stringSteInfo = InStr(1, ZP4_Addr1, " UNIT ")
        stringSteInfo = Right(ZP4_Addr1, Len(ZP4_Addr1) - stringSteInfo)
        ZP4_Leftovers = Replace(ZP4_Leftovers, stringSteInfo, "")
        ZP4_Leftovers = Replace(ZP4_Leftovers, Replace(stringSteInfo, "UNIT ", "UNIT "), "")
    End If
    '20210129 - end
    
    ZP4_City = myValidator.city
    ZP4_State = myValidator.State
    ZP4_Zip = myValidator.Zip
    ZP4_Zip4 = myValidator.Zip4
    ZP4_County = myValidator.County

    '20201228 - we are unsure if we will be getting county back from WinBook
    'ZP4_County = ???
    ZP4_Error = myValidator.Errors
    ZP4_DPVConfirm = myValidator.DpvConfirm
    '20201228 - will we get an actual message?
    'ZP4_ErrMsg = Mid(strTemp, InStr(1, strTemp, Chr(9)) + 1)
    ZP4_Error = " "
    ZP4_ErrMsg = " "
    
    'ZP4_DPVConfirm = Trim(Left(myAddress, InStr(1, myAddress, Chr(124)) - 1))
    'strTemp = Mid(myAddress, InStr(1, myAddress, Chr(124)) + 1)
    'ZP4_Error = Trim(Left(strTemp, InStr(1, strTemp, Chr(124)) - 1))
    'strTemp = Mid(strTemp, InStr(1, strTemp, Chr(124)) + 1)
    'ZP4_Addr1 = Trim(Left(strTemp, InStr(1, strTemp, Chr(124)) - 1))
    'strTemp = Mid(strTemp, InStr(1, strTemp, Chr(124)) + 1)
    'ZP4_Leftovers = Trim(Left(strTemp, InStr(1, strTemp, Chr(124)) - 1))
    'strTemp = Mid(strTemp, InStr(1, strTemp, Chr(124)) + 1)
    'ZP4_City = Trim(Left(strTemp, InStr(1, strTemp, Chr(124)) - 1))
    'strTemp = Mid(strTemp, InStr(1, strTemp, Chr(124)) + 1)
    'ZP4_State = Trim(Left(strTemp, InStr(1, strTemp, Chr(124)) - 1))
    'strTemp = Mid(strTemp, InStr(1, strTemp, Chr(124)) + 1)
    'ZP4_Zip = Trim(Replace(Left(strTemp, InStr(1, strTemp, Chr(124)) - 1), "-", ""))
    'strTemp = Mid(strTemp, InStr(1, strTemp, Chr(124)) + 1)
    'ZP4_Zip4 = strTemp
    If Len(ZP4_Zip) > 5 Then
        ZP4_Zip4 = Mid(ZP4_Zip, 6)
    Else
        'ZP4_Zip4 = " "
    End If
    'strTemp = Mid(strTemp, InStr(1, strTemp, Chr(9)) + 1)
    'ZP4_County = Trim(Left(strTemp, InStr(1, strTemp, Chr(9)) - 1))
    'strTemp = Mid(strTemp, InStr(1, strTemp, Chr(9)) + 1)
    'If InStr(1, strTemp, "DPV") > 0 Then
    '    ZP4_Error = Mid(strTemp, InStr(strTemp, "DPV=") + 4, 1)
    'ElseIf Left(strTemp, 2) = "31" Then
    '    ZP4_Error = "Y"
    'Else
    '    ZP4_ErrMsg = Mid(strTemp, InStr(1, strTemp, Chr(9)) + 1)
    'End If
    If IsNumeric(ZP4_Leftovers) Then
        ZP4_Addr1 = ZP4_Addr1 & " " & ZP4_Leftovers
        ZP4_Leftovers = ""
    End If
    'If IsNumeric(ZP4_Leftovers) Then
    '    ZP4_Addr1 = ZP4_Addr1 & ZP4_Leftovers
    '    ZP4_Leftovers = ""
    'End If
    
    'If ZP4_Leftovers <> "" Then
    '    If (Not (ZP4_Leftovers Like "use *" Or ZP4_Leftovers Like "unit *" Or ZP4_Leftovers Like "tax *" _
            Or ZP4_Leftovers Like "stop *" Or ZP4_Leftovers Like "ste *" Or ZP4_Leftovers Like "slot *" _
            Or ZP4_Leftovers Like "sds *" Or ZP4_Leftovers Like "sdb *" Or ZP4_Leftovers Like "nw*" _
            Or ZP4_Leftovers Like "new *" Or ZP4_Leftovers Like "msc *" Or ZP4_Leftovers Like "mc*" _
            Or ZP4_Leftovers Like "lock*" Or ZP4_Leftovers Like "lb*" Or ZP4_Leftovers Like "file*" Or ZP4_Leftovers Like "lkb*" _
            Or ZP4_Leftovers Like "drwr*" Or ZP4_Leftovers Like "draw*" Or ZP4_Leftovers Like "dpt*" _
            Or ZP4_Leftovers Like "do *" Or ZP4_Leftovers Like "div*" Or ZP4_Leftovers Like "dep*" _
            Or ZP4_Leftovers Like "att*" Or ZP4_Leftovers Like "c o *" Or ZP4_Leftovers Like "c/o *" _
            Or ZP4_Leftovers Like "USE *" Or ZP4_Leftovers Like "UNIT *" Or ZP4_Leftovers Like "TAX *" _
            Or ZP4_Leftovers Like "STOP *" Or ZP4_Leftovers Like "STE *" Or ZP4_Leftovers Like "SLOT *" _
            Or ZP4_Leftovers Like "SDS *" Or ZP4_Leftovers Like "SDB *" Or ZP4_Leftovers Like "NW*" _
            Or ZP4_Leftovers Like "NEW *" Or ZP4_Leftovers Like "MSC *" Or ZP4_Leftovers Like "MC*" _
            Or ZP4_Leftovers Like "LOCK*" Or ZP4_Leftovers Like "LB*" Or ZP4_Leftovers Like "FILE*" Or ZP4_Leftovers Like "LKB*" _
            Or ZP4_Leftovers Like "DRWR*" Or ZP4_Leftovers Like "DRAW*" Or ZP4_Leftovers Like "DPT*" _
            Or ZP4_Leftovers Like "DO *" Or ZP4_Leftovers Like "DIV*" Or ZP4_Leftovers Like "DEP*" _
            Or ZP4_Leftovers Like "ATT*" Or ZP4_Leftovers Like "C O *" Or ZP4_Leftovers Like "C/O *")) _
            And ZP4_Leftovers <> " " Then
    '            ZP4_Leftovers = " "
    '    End If
    'End If

End Function






