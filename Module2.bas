Attribute VB_Name = "Module2"
'****************************************************************
'Microsoft SQL Server 2000
'Visual Basic file generated for DTS Package
'File Name: D:\Transformation\Slim Dev\ExportChekka.bas
'Package Name: ExportChekka
'Package Description:
'Generated Date: 1/12/2007
'Generated Time: 12:40:13 PM
'****************************************************************

Option Explicit
Public goPackageOld As New DTS.Package
Public goPackage As DTS.Package2
Public Sub ExportUnmatchedPPO()
        Set goPackage = goPackageOld

        goPackage.Name = "ExportChekka"
        goPackage.WriteCompletionStatusToNTEventLog = False
        goPackage.FailOnError = False
        goPackage.PackagePriorityClass = 2
        goPackage.MaxConcurrentSteps = 4
        goPackage.LineageOptions = 0
        goPackage.UseTransaction = True
        goPackage.TransactionIsolationLevel = 4096
        goPackage.AutoCommitTransaction = True
        goPackage.RepositoryMetadataOptions = 0
        goPackage.UseOLEDBServiceComponents = True
        goPackage.LogToSQLServer = False
        goPackage.LogServerFlags = 0
        goPackage.FailPackageOnLogFailure = False
        goPackage.ExplicitGlobalVariables = False
        goPackage.PackageType = 0
        


'---------------------------------------------------------------------------
' create package connection information
'---------------------------------------------------------------------------

Dim oConnection As DTS.Connection2

'------------- a new connection defined below.
'For security purposes, the password is never scripted

Set oConnection = goPackage.Connections.New("DTSFlatFile")

        oConnection.ConnectionProperties("Data Source") = strFILEchekka
        oConnection.ConnectionProperties("Mode") = 3
        oConnection.ConnectionProperties("Row Delimiter") = vbCrLf
        oConnection.ConnectionProperties("File Format") = 1
        oConnection.ConnectionProperties("Column Lengths") = "8,50,50,50,50,50,50,80,25,5,20,2,20,2,10,10,20,20,50,20,50,20,20,50,4,20,4,4,4,10,93,50"
        oConnection.ConnectionProperties("Column Delimiter") = ","
        oConnection.ConnectionProperties("File Type") = 1
        oConnection.ConnectionProperties("Skip Rows") = 0
        oConnection.ConnectionProperties("Text Qualifier") = """"
        oConnection.ConnectionProperties("First Row Column Name") = True
        oConnection.ConnectionProperties("Column Names") = "ImpID,Claim,TIN,Faciltiy,Last Name,First Name,BLI ID,Bill Address,Bill City,Bill Zip,Bill County,Bill State,Location County,Loc State,Plan,NetChoice,Hierarchy,Incurred,PPO In,PPO Out,PPO Sent,Lookup Result,Release Flag,Input File,Secondary,Outbound,HCP01,Net Pay,Discount,HCP13,Prev Sent Date,Prev Sent File"
        oConnection.ConnectionProperties("Number of Column") = 32
        oConnection.ConnectionProperties("Text Qualifier Col Mask: 0=no, 1=yes, e.g. 0101") = "01111111111111111111111101100111"
        oConnection.ConnectionProperties("Max characters per delimited column") = 255
        oConnection.ConnectionProperties("Blob Col Mask: 0=no, 1=yes, e.g. 0101") = "00000000000000000000000000000000"
        
        oConnection.Name = "Text File (Destination)"
        oConnection.ID = 2
        oConnection.Reusable = True
        oConnection.ConnectImmediate = False
        oConnection.DataSource = strFILEchekka
        oConnection.ConnectionTimeout = 60
        oConnection.UseTrustedConnection = False
        oConnection.UseDSL = False
        
        'If you have a password for this connection, please uncomment and add your password below.
        'oConnection.Password = "<put the password here>"

goPackage.Connections.Add oConnection
Set oConnection = Nothing

'------------- a new connection defined below.
'For security purposes, the password is never scripted

Set oConnection = goPackage.Connections.New("SQLOLEDB")

        oConnection.ConnectionProperties("Integrated Security") = "SSPI"
        oConnection.ConnectionProperties("Persist Security Info") = True
        oConnection.ConnectionProperties("Initial Catalog") = "SureHit"
        oConnection.ConnectionProperties("Data Source") = prgDB '"BSERVER\FEE_SCHEDULE"
        oConnection.ConnectionProperties("Application Name") = "DTS Designer"
        
        oConnection.Name = "Microsoft OLE DB Provider for SQL Server"
        oConnection.ID = 1
        oConnection.Reusable = True
        oConnection.ConnectImmediate = False
        oConnection.DataSource = prgDB '"BSERVER\FEE_SCHEDULE"
        oConnection.ConnectionTimeout = 60
        oConnection.Catalog = "SureHit"
        oConnection.UseTrustedConnection = False
        oConnection.UseDSL = False
        oConnection.UserID = prgUser
        oConnection.Password = prgPass
        
        'If you have a password for this connection, please uncomment and add your password below.
        'oConnection.Password = "<put the password here>"

goPackage.Connections.Add oConnection
Set oConnection = Nothing

'---------------------------------------------------------------------------
' create package steps information
'---------------------------------------------------------------------------

Dim oStep As DTS.Step2
Dim oPrecConstraint As DTS.PrecedenceConstraint

'------------- a new step defined below

Set oStep = goPackage.Steps.New

        oStep.Name = "DTSStep_DTSDataPumpTask_1"
        oStep.Description = "Transform Data Task: undefined"
        oStep.ExecutionStatus = 1
        oStep.TaskName = "DTSTask_DTSDataPumpTask_1"
        oStep.CommitSuccess = False
        oStep.RollbackFailure = False
        oStep.ScriptLanguage = "VBScript"
        oStep.AddGlobalVariables = True
        oStep.RelativePriority = 3
        oStep.CloseConnection = True
        oStep.ExecuteInMainThread = False
        oStep.IsPackageDSORowset = False
        oStep.JoinTransactionIfPresent = False
        oStep.DisableStep = False
        oStep.FailPackageOnError = False
        
goPackage.Steps.Add oStep
Set oStep = Nothing

'------------- a new step defined below

Set oStep = goPackage.Steps.New

        oStep.Name = "DTSStep_DTSExecuteSQLTask_1"
        oStep.Description = "Execute SQL Task: undefined"
        oStep.ExecutionStatus = 1
        oStep.TaskName = "DTSTask_DTSExecuteSQLTask_1"
        oStep.CommitSuccess = False
        oStep.RollbackFailure = False
        oStep.ScriptLanguage = "VBScript"
        oStep.AddGlobalVariables = True
        oStep.RelativePriority = 3
        oStep.CloseConnection = False
        oStep.ExecuteInMainThread = False
        oStep.IsPackageDSORowset = False
        oStep.JoinTransactionIfPresent = False
        oStep.DisableStep = False
        oStep.FailPackageOnError = False
        
goPackage.Steps.Add oStep
Set oStep = Nothing

'------------- a new step defined below

Set oStep = goPackage.Steps.New

        oStep.Name = "DTSStep_DTSExecuteSQLTask_2"
        oStep.Description = "Execute SQL Task: undefined"
        oStep.ExecutionStatus = 1
        oStep.TaskName = "DTSTask_DTSExecuteSQLTask_2"
        oStep.CommitSuccess = False
        oStep.RollbackFailure = False
        oStep.ScriptLanguage = "VBScript"
        oStep.AddGlobalVariables = True
        oStep.RelativePriority = 3
        oStep.CloseConnection = False
        oStep.ExecuteInMainThread = False
        oStep.IsPackageDSORowset = False
        oStep.JoinTransactionIfPresent = False
        oStep.DisableStep = False
        oStep.FailPackageOnError = False
        
goPackage.Steps.Add oStep
Set oStep = Nothing

'------------- a new step defined below

Set oStep = goPackage.Steps.New

        oStep.Name = "DTSStep_DTSExecuteSQLTask_3"
        oStep.Description = "Execute SQL Task: undefined"
        oStep.ExecutionStatus = 1
        oStep.TaskName = "DTSTask_DTSExecuteSQLTask_3"
        oStep.CommitSuccess = False
        oStep.RollbackFailure = False
        oStep.ScriptLanguage = "VBScript"
        oStep.AddGlobalVariables = True
        oStep.RelativePriority = 3
        oStep.CloseConnection = False
        oStep.ExecuteInMainThread = False
        oStep.IsPackageDSORowset = False
        oStep.JoinTransactionIfPresent = False
        oStep.DisableStep = False
        oStep.FailPackageOnError = False
        
goPackage.Steps.Add oStep
Set oStep = Nothing

'------------- a precedence constraint for steps defined below

Set oStep = goPackage.Steps("DTSStep_DTSDataPumpTask_1")
Set oPrecConstraint = oStep.PrecedenceConstraints.New("DTSStep_DTSExecuteSQLTask_1")
        oPrecConstraint.StepName = "DTSStep_DTSExecuteSQLTask_1"
        oPrecConstraint.PrecedenceBasis = 1
        oPrecConstraint.Value = 0
        
oStep.PrecedenceConstraints.Add oPrecConstraint
Set oPrecConstraint = Nothing

'------------- a precedence constraint for steps defined below

Set oStep = goPackage.Steps("DTSStep_DTSExecuteSQLTask_1")
Set oPrecConstraint = oStep.PrecedenceConstraints.New("DTSStep_DTSExecuteSQLTask_2")
        oPrecConstraint.StepName = "DTSStep_DTSExecuteSQLTask_2"
        oPrecConstraint.PrecedenceBasis = 1
        oPrecConstraint.Value = 0
        
oStep.PrecedenceConstraints.Add oPrecConstraint
Set oPrecConstraint = Nothing

'------------- a precedence constraint for steps defined below

Set oStep = goPackage.Steps("DTSStep_DTSExecuteSQLTask_3")
Set oPrecConstraint = oStep.PrecedenceConstraints.New("DTSStep_DTSDataPumpTask_1")
        oPrecConstraint.StepName = "DTSStep_DTSDataPumpTask_1"
        oPrecConstraint.PrecedenceBasis = 0
        oPrecConstraint.Value = 4
        
oStep.PrecedenceConstraints.Add oPrecConstraint
Set oPrecConstraint = Nothing

'---------------------------------------------------------------------------
' create package tasks information
'---------------------------------------------------------------------------

'------------- call Task_Sub1 for task DTSTask_DTSDataPumpTask_1 (Transform Data Task: undefined)
Call Task_Sub1(goPackage)

'------------- call Task_Sub2 for task DTSTask_DTSExecuteSQLTask_1 (Execute SQL Task: undefined)
Call Task_Sub2(goPackage)

'------------- call Task_Sub3 for task DTSTask_DTSExecuteSQLTask_2 (Execute SQL Task: undefined)
Call Task_Sub3(goPackage)

'------------- call Task_Sub4 for task DTSTask_DTSExecuteSQLTask_3 (Execute SQL Task: undefined)
Call Task_Sub4(goPackage)

'---------------------------------------------------------------------------
' Save or execute package
'---------------------------------------------------------------------------

'goPackage.SaveToSQLServer "(local)", "sa", ""
goPackage.Execute
goPackage.UnInitialize
'to save a package instead of executing it, comment out the executing package line above and uncomment the saving package line
Set goPackage = Nothing

Set goPackageOld = Nothing

End Sub


'------------- define Task_Sub1 for task DTSTask_DTSDataPumpTask_1 (Transform Data Task: undefined)
Public Sub Task_Sub1(ByVal goPackage As Object)

Dim oTask As DTS.Task
Dim oLookup As DTS.LookUp

Dim oCustomTask1 As DTS.DataPumpTask2
Set oTask = goPackage.Tasks.New("DTSDataPumpTask")
Set oCustomTask1 = oTask.CustomTask

        oCustomTask1.Name = "DTSTask_DTSDataPumpTask_1"
        oCustomTask1.Description = "Transform Data Task: undefined"
        oCustomTask1.SourceConnectionID = 1
        oCustomTask1.SourceSQLStatement = "select bli_key 'ImpID',reff8 'Claim', [85_ssn_tin] 'TIN', [85_last_org] 'Faciltiy', [82_last_org] 'Last Name', [82_first] 'First Name', " & vbCrLf
        oCustomTask1.SourceSQLStatement = oCustomTask1.SourceSQLStatement & "bli 'BLI ID', zp4_addr1 'Bill Address', zp4_city 'Bill City', zp4_zip 'Bill Zip', zp4_county 'Bill County', " & vbCrLf
        oCustomTask1.SourceSQLStatement = oCustomTask1.SourceSQLStatement & "zp4_state 'Bill State', zp4_county_fa 'Location County', zp4_state_fa 'Loc State', chekka.ppo_plan 'Plan', chekka.netchoice 'NetChoice'," & vbCrLf
        oCustomTask1.SourceSQLStatement = oCustomTask1.SourceSQLStatement & "all_ppo 'Hierarchy',  " & vbCrLf
        oCustomTask1.SourceSQLStatement = oCustomTask1.SourceSQLStatement & "isnull(substring(service_from,5,2)+ '-' + substring(service_from,7,2) + '-' + left(service_from,4),' ') 'Incurred'," & vbCrLf
        oCustomTask1.SourceSQLStatement = oCustomTask1.SourceSQLStatement & "ppo_code 'PPO In', new_ppo 'PPO Out', isnull(ppo_sent,'****') 'PPO Sent'," & vbCrLf
        oCustomTask1.SourceSQLStatement = oCustomTask1.SourceSQLStatement & "isnull(lookup_result,space(0)) 'Lookup Result', isnull(release_flag,space(0)) 'Release Flag', " & vbCrLf
        oCustomTask1.SourceSQLStatement = oCustomTask1.SourceSQLStatement & "in_file 'Input File', seccy 'Secondary', outty 'Outbound', hcp01 'HCP01', net_pay 'Net Pay', discount 'Discount', " & vbCrLf
        oCustomTask1.SourceSQLStatement = oCustomTask1.SourceSQLStatement & "hcp13segment 'HCP13'," & vbCrLf
        oCustomTask1.SourceSQLStatement = oCustomTask1.SourceSQLStatement & "isnull(datename(month,match_date)+ ' ' + cast(datepart(day,match_date) as varchar) + ', ' + cast(datepart(year,match_date) as varchar),' ') 'Prev Sent Date'," & vbCrLf
        oCustomTask1.SourceSQLStatement = oCustomTask1.SourceSQLStatement & "--isnull(match_date,space(0))," & vbCrLf
        oCustomTask1.SourceSQLStatement = oCustomTask1.SourceSQLStatement & " isnull(match_file,space(0)) 'Prev Sent File' " & vbCrLf
        oCustomTask1.SourceSQLStatement = oCustomTask1.SourceSQLStatement & "from chekka " & vbCrLf
        oCustomTask1.SourceSQLStatement = oCustomTask1.SourceSQLStatement & "order by in_file, seccy desc, outty desc"
        oCustomTask1.DestinationConnectionID = 2
        oCustomTask1.DestinationObjectName = strFILEchekka
        oCustomTask1.ProgressRowCount = 1000
        oCustomTask1.MaximumErrorCount = 0
        oCustomTask1.FetchBufferSize = 1
        oCustomTask1.UseFastLoad = True
        oCustomTask1.InsertCommitSize = 0
        oCustomTask1.ExceptionFileColumnDelimiter = "|"
        oCustomTask1.ExceptionFileRowDelimiter = vbCrLf
        oCustomTask1.AllowIdentityInserts = False
        oCustomTask1.FirstRow = 0
        oCustomTask1.LastRow = 0
        oCustomTask1.FastLoadOptions = 2
        oCustomTask1.ExceptionFileOptions = 1
        oCustomTask1.DataPumpOptions = 0
        
Call oCustomTask1_Trans_Sub1(oCustomTask1)
Call oCustomTask1_Trans_Sub2(oCustomTask1)
                
                
goPackage.Tasks.Add oTask
Set oCustomTask1 = Nothing
Set oTask = Nothing

End Sub

Public Sub oCustomTask1_Trans_Sub1(ByVal oCustomTask1 As Object)

        Dim oTransformation As DTS.Transformation2
        Dim oTransProps As DTS.Properties
        Dim oColumn As DTS.Column
        Set oTransformation = oCustomTask1.Transformations.New("DTSPump.DataPumpTransformCopy")
                oTransformation.Name = "DTSTransformation__1"
                oTransformation.TransformFlags = 63
                oTransformation.ForceSourceBlobsBuffered = 0
                oTransformation.ForceBlobsInMemory = False
                oTransformation.InMemoryBlobSize = 1048576
                oTransformation.TransformPhases = 4
                
                Set oColumn = oTransformation.SourceColumns.New("ImpID", 1)
                        oColumn.Name = "ImpID"
                        oColumn.Ordinal = 1
                        oColumn.Flags = 24
                        oColumn.Size = 0
                        oColumn.DataType = 20
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = False
                        
                oTransformation.SourceColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.SourceColumns.New("Claim", 2)
                        oColumn.Name = "Claim"
                        oColumn.Ordinal = 2
                        oColumn.Flags = 104
                        oColumn.Size = 50
                        oColumn.DataType = 129
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.SourceColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.SourceColumns.New("TIN", 3)
                        oColumn.Name = "TIN"
                        oColumn.Ordinal = 3
                        oColumn.Flags = 104
                        oColumn.Size = 50
                        oColumn.DataType = 130
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.SourceColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.SourceColumns.New("Faciltiy", 4)
                        oColumn.Name = "Faciltiy"
                        oColumn.Ordinal = 4
                        oColumn.Flags = 104
                        oColumn.Size = 50
                        oColumn.DataType = 130
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.SourceColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.SourceColumns.New("Last Name", 5)
                        oColumn.Name = "Last Name"
                        oColumn.Ordinal = 5
                        oColumn.Flags = 104
                        oColumn.Size = 50
                        oColumn.DataType = 130
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.SourceColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.SourceColumns.New("First Name", 6)
                        oColumn.Name = "First Name"
                        oColumn.Ordinal = 6
                        oColumn.Flags = 104
                        oColumn.Size = 50
                        oColumn.DataType = 130
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.SourceColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.SourceColumns.New("BLI ID", 7)
                        oColumn.Name = "BLI ID"
                        oColumn.Ordinal = 7
                        oColumn.Flags = 104
                        oColumn.Size = 50
                        oColumn.DataType = 130
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.SourceColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.SourceColumns.New("Bill Address", 8)
                        oColumn.Name = "Bill Address"
                        oColumn.Ordinal = 8
                        oColumn.Flags = 104
                        oColumn.Size = 80
                        oColumn.DataType = 130
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.SourceColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.SourceColumns.New("Bill City", 9)
                        oColumn.Name = "Bill City"
                        oColumn.Ordinal = 9
                        oColumn.Flags = 104
                        oColumn.Size = 25
                        oColumn.DataType = 130
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.SourceColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.SourceColumns.New("Bill Zip", 10)
                        oColumn.Name = "Bill Zip"
                        oColumn.Ordinal = 10
                        oColumn.Flags = 104
                        oColumn.Size = 5
                        oColumn.DataType = 130
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.SourceColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.SourceColumns.New("Bill County", 11)
                        oColumn.Name = "Bill County"
                        oColumn.Ordinal = 11
                        oColumn.Flags = 104
                        oColumn.Size = 20
                        oColumn.DataType = 129
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.SourceColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.SourceColumns.New("Bill State", 12)
                        oColumn.Name = "Bill State"
                        oColumn.Ordinal = 12
                        oColumn.Flags = 104
                        oColumn.Size = 2
                        oColumn.DataType = 130
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.SourceColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.SourceColumns.New("Location County", 13)
                        oColumn.Name = "Location County"
                        oColumn.Ordinal = 13
                        oColumn.Flags = 104
                        oColumn.Size = 20
                        oColumn.DataType = 129
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.SourceColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.SourceColumns.New("Loc State", 14)
                        oColumn.Name = "Loc State"
                        oColumn.Ordinal = 14
                        oColumn.Flags = 104
                        oColumn.Size = 2
                        oColumn.DataType = 130
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.SourceColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.SourceColumns.New("Plan", 15)
                        oColumn.Name = "Plan"
                        oColumn.Ordinal = 15
                        oColumn.Flags = 104
                        oColumn.Size = 10
                        oColumn.DataType = 129
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.SourceColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.SourceColumns.New("NetChoice", 16)
                        oColumn.Name = "NetChoice"
                        oColumn.Ordinal = 16
                        oColumn.Flags = 104
                        oColumn.Size = 10
                        oColumn.DataType = 129
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.SourceColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.SourceColumns.New("Hierarchy", 17)
                        oColumn.Name = "Hierarchy"
                        oColumn.Ordinal = 17
                        oColumn.Flags = 96
                        oColumn.Size = 50
                        oColumn.DataType = 129
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.SourceColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.SourceColumns.New("PPO In", 18)
                        oColumn.Name = "PPO In"
                        oColumn.Ordinal = 18
                        oColumn.Flags = 104
                        oColumn.Size = 50
                        oColumn.DataType = 130
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.SourceColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.SourceColumns.New("PPO Out", 19)
                        oColumn.Name = "PPO Out"
                        oColumn.Ordinal = 19
                        oColumn.Flags = 104
                        oColumn.Size = 20
                        oColumn.DataType = 129
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.SourceColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.SourceColumns.New("PPO Sent", 20)
                        oColumn.Name = "PPO Sent"
                        oColumn.Ordinal = 20
                        oColumn.Flags = 0
                        oColumn.Size = 50
                        oColumn.DataType = 129
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = False
                        
                oTransformation.SourceColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.SourceColumns.New("Lookup Result", 21)
                        oColumn.Name = "Lookup Result"
                        oColumn.Ordinal = 21
                        oColumn.Flags = 96
                        oColumn.Size = 20
                        oColumn.DataType = 129
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.SourceColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.SourceColumns.New("Release Flag", 22)
                        oColumn.Name = "Release Flag"
                        oColumn.Ordinal = 22
                        oColumn.Flags = 96
                        oColumn.Size = 20
                        oColumn.DataType = 129
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.SourceColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.SourceColumns.New("Input File", 23)
                        oColumn.Name = "Input File"
                        oColumn.Ordinal = 23
                        oColumn.Flags = 104
                        oColumn.Size = 50
                        oColumn.DataType = 130
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.SourceColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.SourceColumns.New("Secondary", 24)
                        oColumn.Name = "Secondary"
                        oColumn.Ordinal = 24
                        oColumn.Flags = 120
                        oColumn.Size = 0
                        oColumn.DataType = 3
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.SourceColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.SourceColumns.New("Outbound", 25)
                        oColumn.Name = "Outbound"
                        oColumn.Ordinal = 25
                        oColumn.Flags = 104
                        oColumn.Size = 20
                        oColumn.DataType = 129
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.SourceColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.SourceColumns.New("HCP01", 26)
                        oColumn.Name = "HCP01"
                        oColumn.Ordinal = 26
                        oColumn.Flags = 104
                        oColumn.Size = 4
                        oColumn.DataType = 129
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.SourceColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.SourceColumns.New("Net Pay", 27)
                        oColumn.Name = "Net Pay"
                        oColumn.Ordinal = 27
                        oColumn.Flags = 120
                        oColumn.Size = 0
                        oColumn.DataType = 4
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.SourceColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.SourceColumns.New("Discount", 28)
                        oColumn.Name = "Discount"
                        oColumn.Ordinal = 28
                        oColumn.Flags = 120
                        oColumn.Size = 0
                        oColumn.DataType = 4
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.SourceColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.SourceColumns.New("HCP13", 29)
                        oColumn.Name = "HCP13"
                        oColumn.Ordinal = 29
                        oColumn.Flags = 120
                        oColumn.Size = 10
                        oColumn.DataType = 129
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.SourceColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.SourceColumns.New("Prev Sent Date", 30)
                        oColumn.Name = "Prev Sent Date"
                        oColumn.Ordinal = 30
                        oColumn.Flags = 0
                        oColumn.Size = 93
                        oColumn.DataType = 130
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = False
                        
                oTransformation.SourceColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.SourceColumns.New("Prev Sent File", 31)
                        oColumn.Name = "Prev Sent File"
                        oColumn.Ordinal = 31
                        oColumn.Flags = 96
                        oColumn.Size = 50
                        oColumn.DataType = 129
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.SourceColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.DestinationColumns.New("ImpID", 1)
                        oColumn.Name = "ImpID"
                        oColumn.Ordinal = 1
                        oColumn.Flags = 0
                        oColumn.Size = 8
                        oColumn.DataType = 8
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.DestinationColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.DestinationColumns.New("Claim", 2)
                        oColumn.Name = "Claim"
                        oColumn.Ordinal = 2
                        oColumn.Flags = 0
                        oColumn.Size = 50
                        oColumn.DataType = 8
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.DestinationColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.DestinationColumns.New("TIN", 3)
                        oColumn.Name = "TIN"
                        oColumn.Ordinal = 3
                        oColumn.Flags = 0
                        oColumn.Size = 50
                        oColumn.DataType = 8
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.DestinationColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.DestinationColumns.New("Faciltiy", 4)
                        oColumn.Name = "Faciltiy"
                        oColumn.Ordinal = 4
                        oColumn.Flags = 0
                        oColumn.Size = 50
                        oColumn.DataType = 8
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.DestinationColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.DestinationColumns.New("Last Name", 5)
                        oColumn.Name = "Last Name"
                        oColumn.Ordinal = 5
                        oColumn.Flags = 0
                        oColumn.Size = 50
                        oColumn.DataType = 8
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.DestinationColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.DestinationColumns.New("First Name", 6)
                        oColumn.Name = "First Name"
                        oColumn.Ordinal = 6
                        oColumn.Flags = 0
                        oColumn.Size = 50
                        oColumn.DataType = 8
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.DestinationColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.DestinationColumns.New("BLI ID", 7)
                        oColumn.Name = "BLI ID"
                        oColumn.Ordinal = 7
                        oColumn.Flags = 0
                        oColumn.Size = 50
                        oColumn.DataType = 8
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.DestinationColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.DestinationColumns.New("Bill Address", 8)
                        oColumn.Name = "Bill Address"
                        oColumn.Ordinal = 8
                        oColumn.Flags = 0
                        oColumn.Size = 80
                        oColumn.DataType = 8
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.DestinationColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.DestinationColumns.New("Bill City", 9)
                        oColumn.Name = "Bill City"
                        oColumn.Ordinal = 9
                        oColumn.Flags = 0
                        oColumn.Size = 25
                        oColumn.DataType = 8
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.DestinationColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.DestinationColumns.New("Bill Zip", 10)
                        oColumn.Name = "Bill Zip"
                        oColumn.Ordinal = 10
                        oColumn.Flags = 0
                        oColumn.Size = 5
                        oColumn.DataType = 8
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.DestinationColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.DestinationColumns.New("Bill County", 11)
                        oColumn.Name = "Bill County"
                        oColumn.Ordinal = 11
                        oColumn.Flags = 0
                        oColumn.Size = 20
                        oColumn.DataType = 8
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.DestinationColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.DestinationColumns.New("Bill State", 12)
                        oColumn.Name = "Bill State"
                        oColumn.Ordinal = 12
                        oColumn.Flags = 0
                        oColumn.Size = 2
                        oColumn.DataType = 8
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.DestinationColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.DestinationColumns.New("Location County", 13)
                        oColumn.Name = "Location County"
                        oColumn.Ordinal = 13
                        oColumn.Flags = 0
                        oColumn.Size = 20
                        oColumn.DataType = 8
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.DestinationColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.DestinationColumns.New("Loc State", 14)
                        oColumn.Name = "Loc State"
                        oColumn.Ordinal = 14
                        oColumn.Flags = 0
                        oColumn.Size = 2
                        oColumn.DataType = 8
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.DestinationColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.DestinationColumns.New("Plan", 15)
                        oColumn.Name = "Plan"
                        oColumn.Ordinal = 15
                        oColumn.Flags = 0
                        oColumn.Size = 10
                        oColumn.DataType = 8
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.DestinationColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.DestinationColumns.New("NetChoice", 16)
                        oColumn.Name = "NetChoice"
                        oColumn.Ordinal = 16
                        oColumn.Flags = 0
                        oColumn.Size = 10
                        oColumn.DataType = 8
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.DestinationColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.DestinationColumns.New("Hierarchy", 17)
                        oColumn.Name = "Hierarchy"
                        oColumn.Ordinal = 17
                        oColumn.Flags = 0
                        oColumn.Size = 50
                        oColumn.DataType = 8
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.DestinationColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.DestinationColumns.New("PPO In", 18)
                        oColumn.Name = "PPO In"
                        oColumn.Ordinal = 18
                        oColumn.Flags = 0
                        oColumn.Size = 50
                        oColumn.DataType = 8
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.DestinationColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.DestinationColumns.New("PPO Out", 19)
                        oColumn.Name = "PPO Out"
                        oColumn.Ordinal = 19
                        oColumn.Flags = 0
                        oColumn.Size = 20
                        oColumn.DataType = 8
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.DestinationColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.DestinationColumns.New("PPO Sent", 20)
                        oColumn.Name = "PPO Sent"
                        oColumn.Ordinal = 20
                        oColumn.Flags = 0
                        oColumn.Size = 50
                        oColumn.DataType = 8
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.DestinationColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.DestinationColumns.New("Lookup Result", 21)
                        oColumn.Name = "Lookup Result"
                        oColumn.Ordinal = 21
                        oColumn.Flags = 0
                        oColumn.Size = 20
                        oColumn.DataType = 8
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.DestinationColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.DestinationColumns.New("Release Flag", 22)
                        oColumn.Name = "Release Flag"
                        oColumn.Ordinal = 22
                        oColumn.Flags = 0
                        oColumn.Size = 20
                        oColumn.DataType = 8
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.DestinationColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.DestinationColumns.New("Input File", 23)
                        oColumn.Name = "Input File"
                        oColumn.Ordinal = 23
                        oColumn.Flags = 0
                        oColumn.Size = 50
                        oColumn.DataType = 8
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.DestinationColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.DestinationColumns.New("Secondary", 24)
                        oColumn.Name = "Secondary"
                        oColumn.Ordinal = 24
                        oColumn.Flags = 0
                        oColumn.Size = 4
                        oColumn.DataType = 8
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.DestinationColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.DestinationColumns.New("Outbound", 25)
                        oColumn.Name = "Outbound"
                        oColumn.Ordinal = 25
                        oColumn.Flags = 0
                        oColumn.Size = 20
                        oColumn.DataType = 8
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.DestinationColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.DestinationColumns.New("HCP01", 26)
                        oColumn.Name = "HCP01"
                        oColumn.Ordinal = 26
                        oColumn.Flags = 0
                        oColumn.Size = 4
                        oColumn.DataType = 8
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.DestinationColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.DestinationColumns.New("Net Pay", 27)
                        oColumn.Name = "Net Pay"
                        oColumn.Ordinal = 27
                        oColumn.Flags = 0
                        oColumn.Size = 4
                        oColumn.DataType = 8
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.DestinationColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.DestinationColumns.New("Discount", 28)
                        oColumn.Name = "Discount"
                        oColumn.Ordinal = 28
                        oColumn.Flags = 0
                        oColumn.Size = 4
                        oColumn.DataType = 8
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.DestinationColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.DestinationColumns.New("HCP13", 29)
                        oColumn.Name = "HCP13"
                        oColumn.Ordinal = 29
                        oColumn.Flags = 0
                        oColumn.Size = 10
                        oColumn.DataType = 8
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.DestinationColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.DestinationColumns.New("Prev Sent Date", 30)
                        oColumn.Name = "Prev Sent Date"
                        oColumn.Ordinal = 30
                        oColumn.Flags = 0
                        oColumn.Size = 93
                        oColumn.DataType = 8
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.DestinationColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.DestinationColumns.New("Prev Sent File", 31)
                        oColumn.Name = "Prev Sent File"
                        oColumn.Ordinal = 31
                        oColumn.Flags = 0
                        oColumn.Size = 50
                        oColumn.DataType = 8
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.DestinationColumns.Add oColumn
                Set oColumn = Nothing

        Set oTransProps = oTransformation.TransformServerProperties

                
        Set oTransProps = Nothing

        oCustomTask1.Transformations.Add oTransformation
        Set oTransformation = Nothing

End Sub

Public Sub oCustomTask1_Trans_Sub2(ByVal oCustomTask1 As Object)

        Dim oTransformation As DTS.Transformation2
        Dim oTransProps As DTS.Properties
        Dim oColumn As DTS.Column
        Set oTransformation = oCustomTask1.Transformations.New("DTSPump.DataPumpTransformCopy")
                oTransformation.Name = "DTSTransformation__2"
                oTransformation.TransformFlags = 63
                oTransformation.ForceSourceBlobsBuffered = 0
                oTransformation.ForceBlobsInMemory = False
                oTransformation.InMemoryBlobSize = 1048576
                oTransformation.TransformPhases = 4
                
                Set oColumn = oTransformation.SourceColumns.New("Incurred", 1)
                        oColumn.Name = "Incurred"
                        oColumn.Ordinal = 1
                        oColumn.Flags = 104
                        oColumn.Size = 20
                        oColumn.DataType = 129
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.SourceColumns.Add oColumn
                Set oColumn = Nothing

                Set oColumn = oTransformation.DestinationColumns.New("Incurred", 1)
                        oColumn.Name = "Incurred"
                        oColumn.Ordinal = 1
                        oColumn.Flags = 0
                        oColumn.Size = 20
                        oColumn.DataType = 8
                        oColumn.Precision = 0
                        oColumn.NumericScale = 0
                        oColumn.Nullable = True
                        
                oTransformation.DestinationColumns.Add oColumn
                Set oColumn = Nothing

        Set oTransProps = oTransformation.TransformServerProperties

                
        Set oTransProps = Nothing

        oCustomTask1.Transformations.Add oTransformation
        Set oTransformation = Nothing

End Sub

'------------- define Task_Sub2 for task DTSTask_DTSExecuteSQLTask_1 (Execute SQL Task: undefined)
Public Sub Task_Sub2(ByVal goPackage As Object)

Dim oTask As DTS.Task
Dim oLookup As DTS.LookUp

Dim oCustomTask2 As DTS.ExecuteSQLTask2
Set oTask = goPackage.Tasks.New("DTSExecuteSQLTask")
Set oCustomTask2 = oTask.CustomTask

        oCustomTask2.Name = "DTSTask_DTSExecuteSQLTask_1"
        oCustomTask2.Description = "Execute SQL Task: undefined"
        oCustomTask2.SQLStatement = "declare @plan as varchar(20)" & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "declare @bli as varchar(20)" & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "declare @num as int" & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "declare @one as datetime" & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "declare @two as datetime" & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "declare @three as datetime" & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "declare @i as int" & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "declare @choice as varchar(50)" & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "declare @final as varchar(50)" & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "declare @here as varchar(10)" & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "declare hit cursor for" & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "select bli_key, count(ord), chekka.ppo_plan, chekka.netchoice " & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "from chekka join client_plan ON chekka.ppo_plan=client_plan.ppo_plan and chekka.netchoice=client_plan.netchoice" & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "group by bli_key, chekka.ppo_plan, chekka.netchoice " & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "OPEN hit" & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "FETCH NEXT FROM HIT" & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "INTO @bli, @num, @plan, @choice" & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "WHILE @@FETCH_STATUS = 0" & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "Begin" & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "       set @i=1" & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "       set @final=space(0)" & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "       while @i <= @num" & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "       begin" & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "               select @here = ppo_match, @one = convert(datetime,isnull(Service_From,getdate()),212), " & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "               @two=convert(datetime,isnull(eff,'20040101'),212) , " & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "               @three=convert(datetime,isnull(trm,'20101231'),212)  " & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "               from chekka join client_plan ON chekka.ppo_plan=client_plan.ppo_plan and chekka.netchoice=client_plan.netchoice" & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "               where chekka.ppo_plan=@plan and chekka.netchoice=@choice and ord=@i and bli_key=@bli" & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "               if @i=1" & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "               begin" & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "                       if (@one between @two and @three)" & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "                       begin" & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "                               set @final = @here" & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "                       end" & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "               end" & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "               else" & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "               begin" & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "                       if (@one between @two and @three)" & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "                       begin" & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "                               set @final = @final + ', ' + @here" & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "                       end" & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "               end" & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "               set @i=@i + 1" & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "               select @one, @two, @three" & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "       end" & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "Update Chekka set all_ppo=@final where bli_key=@bli and lookup_result<>'Repriced' and lookup_result NOT LIKE '%(T1%' and lookup_result NOT LIKE '%Special%'" & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "FETCH NEXT FROM hit" & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "INTO @bli, @num, @plan, @choice" & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "END" & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "CLOSE hit" & vbCrLf
        oCustomTask2.SQLStatement = oCustomTask2.SQLStatement & "DEALLOCATE hit"
        oCustomTask2.ConnectionID = 1
        oCustomTask2.CommandTimeout = 0
        oCustomTask2.OutputAsRecordset = False
        
goPackage.Tasks.Add oTask
Set oCustomTask2 = Nothing
Set oTask = Nothing

End Sub

'------------- define Task_Sub3 for task DTSTask_DTSExecuteSQLTask_2 (Execute SQL Task: undefined)
Public Sub Task_Sub3(ByVal goPackage As Object)

Dim oTask As DTS.Task
Dim oLookup As DTS.LookUp

Dim oCustomTask3 As DTS.ExecuteSQLTask2
Set oTask = goPackage.Tasks.New("DTSExecuteSQLTask")
Set oCustomTask3 = oTask.CustomTask

        oCustomTask3.Name = "DTSTask_DTSExecuteSQLTask_2"
        oCustomTask3.Description = "Execute SQL Task: undefined"
        oCustomTask3.SQLStatement = "alter table chekka add all_ppo varchar(50)"
        oCustomTask3.ConnectionID = 1
        oCustomTask3.CommandTimeout = 0
        oCustomTask3.OutputAsRecordset = False
        
goPackage.Tasks.Add oTask
Set oCustomTask3 = Nothing
Set oTask = Nothing

End Sub

'------------- define Task_Sub4 for task DTSTask_DTSExecuteSQLTask_3 (Execute SQL Task: undefined)
Public Sub Task_Sub4(ByVal goPackage As Object)

Dim oTask As DTS.Task
Dim oLookup As DTS.LookUp

Dim oCustomTask4 As DTS.ExecuteSQLTask2
Set oTask = goPackage.Tasks.New("DTSExecuteSQLTask")
Set oCustomTask4 = oTask.CustomTask

        oCustomTask4.Name = "DTSTask_DTSExecuteSQLTask_3"
        oCustomTask4.Description = "Execute SQL Task: undefined"
        oCustomTask4.SQLStatement = "alter table Chekka drop column all_ppo"
        oCustomTask4.ConnectionID = 1
        oCustomTask4.CommandTimeout = 0
        oCustomTask4.OutputAsRecordset = False
        
goPackage.Tasks.Add oTask
Set oCustomTask4 = Nothing
Set oTask = Nothing

End Sub


