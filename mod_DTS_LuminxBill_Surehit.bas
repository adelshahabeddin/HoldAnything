Attribute VB_Name = "mod_DTS_LuminxBill_Surehit"
Option Explicit
Public goPackageOld As New DTS.Package
Public goPackage As DTS.Package2

Public Sub ExecuteDTS_LuminxBill_SureHit_Client()
    Set goPackage = goPackageOld

    goPackage.Name = "LuminxBill_SureHit"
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

'------------- a new connection defined below.
'For security purposes, the password is never scripted

Set oConnection = goPackage.Connections.New("SQLOLEDB")

    oConnection.ConnectionProperties("Integrated Security") = "SSPI"
    oConnection.ConnectionProperties("Persist Security Info") = True
    oConnection.ConnectionProperties("Initial Catalog") = "SureHit"
    oConnection.ConnectionProperties("Data Source") = prgDB '"BSERVER\FEE_SCHEDULE"
    oConnection.ConnectionProperties("Application Name") = "DTS Designer"
    
    oConnection.Name = "Microsoft OLE DB Provider for SQL Server 2"
    oConnection.ID = 2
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
    oStep.CloseConnection = False
    oStep.ExecuteInMainThread = False
    oStep.IsPackageDSORowset = False
    oStep.JoinTransactionIfPresent = False
    oStep.DisableStep = False
    oStep.FailPackageOnError = False
    
goPackage.Steps.Add oStep
Set oStep = Nothing

'---------------------------------------------------------------------------
' create package tasks information
'---------------------------------------------------------------------------

'------------- call Task_Sub1 for task DTSTask_DTSDataPumpTask_1 (Transform Data Task: undefined)
Call Task_Sub1(goPackage)

'---------------------------------------------------------------------------
' Save or execute package
'---------------------------------------------------------------------------

'goPackage.SaveToSQLServer "(local)", "sa", ""
goPackage.Execute
tracePackageError goPackage
goPackage.UnInitialize
'to save a package instead of executing it, comment out the executing package lines above and uncomment the saving package line
Set goPackage = Nothing

Set goPackageOld = Nothing

End Sub


'-----------------------------------------------------------------------------
' error reporting using step.GetExecutionErrorInfo after execution
'-----------------------------------------------------------------------------
Public Sub tracePackageError(oPackage As DTS.Package)
Dim ErrorCode As Long
Dim ErrorSource As String
Dim ErrorDescription As String
Dim ErrorHelpFile As String
Dim ErrorHelpContext As Long
Dim ErrorIDofInterfaceWithError As String
Dim i As Integer

    For i = 1 To oPackage.Steps.count
        If oPackage.Steps(i).ExecutionResult = DTSStepExecResult_Failure Then
            oPackage.Steps(i).GetExecutionErrorInfo ErrorCode, ErrorSource, ErrorDescription, _
                    ErrorHelpFile, ErrorHelpContext, ErrorIDofInterfaceWithError
            MsgBox oPackage.Steps(i).Name & " failed" & vbCrLf & ErrorSource & vbCrLf & ErrorDescription
        End If
    Next i

End Sub

'------------- define Task_Sub1 for task DTSTask_DTSDataPumpTask_1 (Transform Data Task: undefined)
Public Sub Task_Sub1(ByVal goPackage As Object)

Dim oTask As DTS.Task
Dim oLookup As DTS.LookUp

Dim oCustomTask1 As DTS.DataPumpTask2
Set oTask = goPackage.Tasks.New("DTSDataPumpTask")
oTask.Name = "DTSTask_DTSDataPumpTask_1"
Set oCustomTask1 = oTask.CustomTask

    oCustomTask1.Name = "DTSTask_DTSDataPumpTask_1"
    oCustomTask1.Description = "Transform Data Task: undefined"
    oCustomTask1.SourceConnectionID = 1
    'oCustomTask1.SourceObjectName = "[Surehit].[dbo].[Outbound_EDI_Providers]"
    'oCustomTask1.SourceObjectName = "[" & STRCLIENT_CODE & "].[dbo].[Eldorado1]"
    oCustomTask1.SourceObjectName = "[" & STRCLIENT_CODE & "].[dbo].[Outbound_EDI_Providers]"
    oCustomTask1.DestinationConnectionID = 2
    'oCustomTask1.DestinationObjectName = "[SureHit].[dbo].[Luminx1]"
    oCustomTask1.SourceObjectName = "[" & STRCLIENT_CODE & "].[dbo].[Luminx1]"
    oCustomTask1.ProgressRowCount = 1000
    oCustomTask1.MaximumErrorCount = 0
    oCustomTask1.FetchBufferSize = 1
    oCustomTask1.UseFastLoad = True
    oCustomTask1.InsertCommitSize = 0
    oCustomTask1.ExceptionFileColumnDelimiter = "|"
    oCustomTask1.ExceptionFileRowDelimiter = vbCrLf
    oCustomTask1.AllowIdentityInserts = False
    oCustomTask1.FirstRow = "0"
    oCustomTask1.LastRow = "0"
    oCustomTask1.FastLoadOptions = 2
    oCustomTask1.ExceptionFileOptions = 1
    oCustomTask1.DataPumpOptions = 0
    
Call oCustomTask1_Trans_Sub1(oCustomTask1)
Call oCustomTask1_Trans_Sub2(oCustomTask1)
Call oCustomTask1_Trans_Sub3(oCustomTask1)
Call oCustomTask1_Trans_Sub4(oCustomTask1)
Call oCustomTask1_Trans_Sub5(oCustomTask1)
Call oCustomTask1_Trans_Sub6(oCustomTask1)
Call oCustomTask1_Trans_Sub7(oCustomTask1)
Call oCustomTask1_Trans_Sub8(oCustomTask1)
Call oCustomTask1_Trans_Sub9(oCustomTask1)
Call oCustomTask1_Trans_Sub10(oCustomTask1)
Call oCustomTask1_Trans_Sub11(oCustomTask1)
'Call oCustomTask1_Trans_Sub12(oCustomTask1)
'Call oCustomTask1_Trans_Sub13(oCustomTask1)
'Call oCustomTask1_Trans_Sub14(oCustomTask1)
'Call oCustomTask1_Trans_Sub15(oCustomTask1)
'Call oCustomTask1_Trans_Sub16(oCustomTask1)
Call oCustomTask1_Trans_Sub17(oCustomTask1)
'Call oCustomTask1_Trans_Sub18(oCustomTask1)
'Call oCustomTask1_Trans_Sub19(oCustomTask1)
'Call oCustomTask1_Trans_Sub20(oCustomTask1)
'Call oCustomTask1_Trans_Sub21(oCustomTask1)
'Call oCustomTask1_Trans_Sub22(oCustomTask1)
'Call oCustomTask1_Trans_Sub23(oCustomTask1)
'Call oCustomTask1_Trans_Sub24(oCustomTask1)
'Call oCustomTask1_Trans_Sub25(oCustomTask1)
Call oCustomTask1_Trans_Sub26(oCustomTask1)
Call oCustomTask1_Trans_Sub27(oCustomTask1)
Call oCustomTask1_Trans_Sub28(oCustomTask1)
Call oCustomTask1_Trans_Sub29(oCustomTask1)
Call oCustomTask1_Trans_Sub30(oCustomTask1)
Call oCustomTask1_Trans_Sub31(oCustomTask1)
'Call oCustomTask1_Trans_Sub32(oCustomTask1)
Call oCustomTask1_Trans_Sub33(oCustomTask1)
'Call oCustomTask1_Trans_Sub34(oCustomTask1)
Call oCustomTask1_Trans_Sub35(oCustomTask1)
'Call oCustomTask1_Trans_Sub36(oCustomTask1)
Call oCustomTask1_Trans_Sub37(oCustomTask1)
'DJS - 20090514 - added sub 38 - PTE_Type
Call oCustomTask1_Trans_Sub38(oCustomTask1)
'DJS - - 20130307 - added sub 39 - 85_country goes as the PTELICNBR
Call oCustomTask1_Trans_Sub39(oCustomTask1)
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
        
        Set oColumn = oTransformation.SourceColumns.New("Office_Sent", 1)
        'Set oColumn = oTransformation.SourceColumns.New("85_Last_org", 1)
            oColumn.Name = "Office_Sent"
            oColumn.Ordinal = 1
            oColumn.Flags = 0
            oColumn.Size = 0
            oColumn.DataType = 0
            oColumn.Precision = 0
            oColumn.NumericScale = 0
            oColumn.Nullable = True
            
        oTransformation.SourceColumns.Add oColumn
        Set oColumn = Nothing

        Set oColumn = oTransformation.DestinationColumns.New("Fac_Name", 1)
            oColumn.Name = "Fac_Name"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 40
            oColumn.DataType = 130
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
        
        Set oColumn = oTransformation.SourceColumns.New("82_Last_org", 1)
            oColumn.Name = "82_Last_org"
            oColumn.Ordinal = 1
            oColumn.Flags = 0
            oColumn.Size = 0
            oColumn.DataType = 0
            oColumn.Precision = 0
            oColumn.NumericScale = 0
            oColumn.Nullable = True
            
        oTransformation.SourceColumns.Add oColumn
        Set oColumn = Nothing

        Set oColumn = oTransformation.DestinationColumns.New("Last Name", 1)
            oColumn.Name = "Last Name"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 15
            oColumn.DataType = 130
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

Public Sub oCustomTask1_Trans_Sub3(ByVal oCustomTask1 As Object)

    Dim oTransformation As DTS.Transformation2
    Dim oTransProps As DTS.Properties
    Dim oColumn As DTS.Column
    Set oTransformation = oCustomTask1.Transformations.New("DTSPump.DataPumpTransformCopy")
        oTransformation.Name = "DTSTransformation__3"
        oTransformation.TransformFlags = 63
        oTransformation.ForceSourceBlobsBuffered = 0
        oTransformation.ForceBlobsInMemory = False
        oTransformation.InMemoryBlobSize = 1048576
        oTransformation.TransformPhases = 4
        
        Set oColumn = oTransformation.SourceColumns.New("82_First", 1)
            oColumn.Name = "82_First"
            oColumn.Ordinal = 1
            oColumn.Flags = 0
            oColumn.Size = 0
            oColumn.DataType = 0
            oColumn.Precision = 0
            oColumn.NumericScale = 0
            oColumn.Nullable = True
            
        oTransformation.SourceColumns.Add oColumn
        Set oColumn = Nothing

        Set oColumn = oTransformation.DestinationColumns.New("First Name", 1)
            oColumn.Name = "First Name"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 15
            oColumn.DataType = 130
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

Public Sub oCustomTask1_Trans_Sub4(ByVal oCustomTask1 As Object)

    Dim oTransformation As DTS.Transformation2
    Dim oTransProps As DTS.Properties
    Dim oColumn As DTS.Column
    Set oTransformation = oCustomTask1.Transformations.New("DTSPump.DataPumpTransformCopy")
        oTransformation.Name = "DTSTransformation__4"
        oTransformation.TransformFlags = 63
        oTransformation.ForceSourceBlobsBuffered = 0
        oTransformation.ForceBlobsInMemory = False
        oTransformation.InMemoryBlobSize = 1048576
        oTransformation.TransformPhases = 4
        
        Set oColumn = oTransformation.SourceColumns.New("82_Middle", 1)
            oColumn.Name = "82_Middle"
            oColumn.Ordinal = 1
            oColumn.Flags = 0
            oColumn.Size = 0
            oColumn.DataType = 0
            oColumn.Precision = 0
            oColumn.NumericScale = 0
            oColumn.Nullable = True
            
        oTransformation.SourceColumns.Add oColumn
        Set oColumn = Nothing

        Set oColumn = oTransformation.DestinationColumns.New("Middle Init", 1)
            oColumn.Name = "Middle Init"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 1
            oColumn.DataType = 130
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

Public Sub oCustomTask1_Trans_Sub5(ByVal oCustomTask1 As Object)

    Dim oTransformation As DTS.Transformation2
    Dim oTransProps As DTS.Properties
    Dim oColumn As DTS.Column
    Set oTransformation = oCustomTask1.Transformations.New("DTSPump.DataPumpTransformCopy")
        oTransformation.Name = "DTSTransformation__5"
        oTransformation.TransformFlags = 63
        oTransformation.ForceSourceBlobsBuffered = 0
        oTransformation.ForceBlobsInMemory = False
        oTransformation.InMemoryBlobSize = 1048576
        oTransformation.TransformPhases = 4
        
        Set oColumn = oTransformation.SourceColumns.New("LMX_Tax_Type", 1)
            oColumn.Name = "LMX_Tax_Type"
            oColumn.Ordinal = 1
            oColumn.Flags = 0
            oColumn.Size = 0
            oColumn.DataType = 0
            oColumn.Precision = 0
            oColumn.NumericScale = 0
            oColumn.Nullable = True
            
        oTransformation.SourceColumns.Add oColumn
        Set oColumn = Nothing

        Set oColumn = oTransformation.DestinationColumns.New("Tax_Type", 1)
            oColumn.Name = "Tax_Type"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 6
            oColumn.DataType = 130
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

Public Sub oCustomTask1_Trans_Sub6(ByVal oCustomTask1 As Object)

    Dim oTransformation As DTS.Transformation2
    Dim oTransProps As DTS.Properties
    Dim oColumn As DTS.Column
    Set oTransformation = oCustomTask1.Transformations.New("DTSPump.DataPumpTransformCopy")
        oTransformation.Name = "DTSTransformation__6"
        oTransformation.TransformFlags = 63
        oTransformation.ForceSourceBlobsBuffered = 0
        oTransformation.ForceBlobsInMemory = False
        oTransformation.InMemoryBlobSize = 1048576
        oTransformation.TransformPhases = 4
        
        Set oColumn = oTransformation.SourceColumns.New("PRV_Degree", 1)
            oColumn.Name = "PRV_Degree"
            oColumn.Ordinal = 1
            oColumn.Flags = 0
            oColumn.Size = 0
            oColumn.DataType = 0
            oColumn.Precision = 0
            oColumn.NumericScale = 0
            oColumn.Nullable = True
            
        oTransformation.SourceColumns.Add oColumn
        Set oColumn = Nothing

        Set oColumn = oTransformation.DestinationColumns.New("Degree", 1)
            oColumn.Name = "Degree"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 5
            oColumn.DataType = 130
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

Public Sub oCustomTask1_Trans_Sub7(ByVal oCustomTask1 As Object)

    Dim oTransformation As DTS.Transformation2
    Dim oTransProps As DTS.Properties
    Dim oColumn As DTS.Column
    Set oTransformation = oCustomTask1.Transformations.New("DTSPump.DataPumpTransformCopy")
        oTransformation.Name = "DTSTransformation__10"
        oTransformation.TransformFlags = 63
        oTransformation.ForceSourceBlobsBuffered = 0
        oTransformation.ForceBlobsInMemory = False
        oTransformation.InMemoryBlobSize = 1048576
        oTransformation.TransformPhases = 4
        
        Set oColumn = oTransformation.SourceColumns.New("ZP4_State", 1)
            oColumn.Name = "ZP4_State"
            oColumn.Ordinal = 1
            oColumn.Flags = 0
            oColumn.Size = 0
            oColumn.DataType = 0
            oColumn.Precision = 0
            oColumn.NumericScale = 0
            oColumn.Nullable = True
            
        oTransformation.SourceColumns.Add oColumn
        Set oColumn = Nothing

        Set oColumn = oTransformation.DestinationColumns.New("State", 1)
            oColumn.Name = "State"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 2
            oColumn.DataType = 130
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

Public Sub oCustomTask1_Trans_Sub8(ByVal oCustomTask1 As Object)

    Dim oTransformation As DTS.Transformation2
    Dim oTransProps As DTS.Properties
    Dim oColumn As DTS.Column
    Set oTransformation = oCustomTask1.Transformations.New("DTSPump.DataPumpTransformCopy")
        oTransformation.Name = "DTSTransformation__11"
        oTransformation.TransformFlags = 63
        oTransformation.ForceSourceBlobsBuffered = 0
        oTransformation.ForceBlobsInMemory = False
        oTransformation.InMemoryBlobSize = 1048576
        oTransformation.TransformPhases = 4
        
        Set oColumn = oTransformation.SourceColumns.New("ZP4_Zip", 1)
            oColumn.Name = "ZP4_Zip"
            oColumn.Ordinal = 1
            oColumn.Flags = 0
            oColumn.Size = 0
            oColumn.DataType = 0
            oColumn.Precision = 0
            oColumn.NumericScale = 0
            oColumn.Nullable = True
            
        oTransformation.SourceColumns.Add oColumn
        Set oColumn = Nothing

        Set oColumn = oTransformation.DestinationColumns.New("Zip", 1)
            oColumn.Name = "Zip"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 5
            oColumn.DataType = 130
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

Public Sub oCustomTask1_Trans_Sub9(ByVal oCustomTask1 As Object)

    Dim oTransformation As DTS.Transformation2
    Dim oTransProps As DTS.Properties
    Dim oColumn As DTS.Column
    Set oTransformation = oCustomTask1.Transformations.New("DTSPump.DataPumpTransformCopy")
        oTransformation.Name = "DTSTransformation__12"
        oTransformation.TransformFlags = 63
        oTransformation.ForceSourceBlobsBuffered = 0
        oTransformation.ForceBlobsInMemory = False
        oTransformation.InMemoryBlobSize = 1048576
        oTransformation.TransformPhases = 4
        
        Set oColumn = oTransformation.SourceColumns.New("ZP4_Zip4", 1)
            oColumn.Name = "ZP4_Zip4"
            oColumn.Ordinal = 1
            oColumn.Flags = 0
            oColumn.Size = 0
            oColumn.DataType = 0
            oColumn.Precision = 0
            oColumn.NumericScale = 0
            oColumn.Nullable = True
            
        oTransformation.SourceColumns.Add oColumn
        Set oColumn = Nothing

        Set oColumn = oTransformation.DestinationColumns.New("Zip+4", 1)
            oColumn.Name = "Zip+4"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 4
            oColumn.DataType = 130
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

Public Sub oCustomTask1_Trans_Sub10(ByVal oCustomTask1 As Object)

    Dim oTransformation As DTS.Transformation2
    Dim oTransProps As DTS.Properties
    Dim oColumn As DTS.Column
    Set oTransformation = oCustomTask1.Transformations.New("DTSPump.DataPumpTransformCopy")
        oTransformation.Name = "DTSTransformation__13"
        oTransformation.TransformFlags = 63
        oTransformation.ForceSourceBlobsBuffered = 0
        oTransformation.ForceBlobsInMemory = False
        oTransformation.InMemoryBlobSize = 1048576
        oTransformation.TransformPhases = 4
        
        Set oColumn = oTransformation.SourceColumns.New("Spec_Code", 1)
            oColumn.Name = "Spec_Code"
            oColumn.Ordinal = 1
            oColumn.Flags = 0
            oColumn.Size = 0
            oColumn.DataType = 0
            oColumn.Precision = 0
            oColumn.NumericScale = 0
            oColumn.Nullable = True
            
        oTransformation.SourceColumns.Add oColumn
        Set oColumn = Nothing

        Set oColumn = oTransformation.DestinationColumns.New("Spec1", 1)
            oColumn.Name = "Spec1"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 3
            oColumn.DataType = 130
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

Public Sub oCustomTask1_Trans_Sub11(ByVal oCustomTask1 As Object)

    Dim oTransformation As DTS.Transformation2
    Dim oTransProps As DTS.Properties
    Dim oColumn As DTS.Column
    Set oTransformation = oCustomTask1.Transformations.New("DTSPump.DataPumpTransformCopy")
        oTransformation.Name = "DTSTransformation__14"
        oTransformation.TransformFlags = 63
        oTransformation.ForceSourceBlobsBuffered = 0
        oTransformation.ForceBlobsInMemory = False
        oTransformation.InMemoryBlobSize = 1048576
        oTransformation.TransformPhases = 4
        
        Set oColumn = oTransformation.SourceColumns.New("85_SSN_TIN", 1)
            oColumn.Name = "85_SSN_TIN"
            oColumn.Ordinal = 1
            oColumn.Flags = 0
            oColumn.Size = 0
            oColumn.DataType = 0
            oColumn.Precision = 0
            oColumn.NumericScale = 0
            oColumn.Nullable = True
            
        oTransformation.SourceColumns.Add oColumn
        Set oColumn = Nothing

        Set oColumn = oTransformation.DestinationColumns.New("TIN", 1)
            oColumn.Name = "TIN"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 9
            oColumn.DataType = 130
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

Public Sub oCustomTask1_Trans_Sub12(ByVal oCustomTask1 As Object)

    Dim oTransformation As DTS.Transformation2
    Dim oTransProps As DTS.Properties
    Dim oColumn As DTS.Column
    Set oTransformation = oCustomTask1.Transformations.New("DTSPump.DataPumpTransformScript")
        oTransformation.Name = "DTSTransformation__15"
        oTransformation.TransformFlags = 63
        oTransformation.ForceSourceBlobsBuffered = 0
        oTransformation.ForceBlobsInMemory = False
        oTransformation.InMemoryBlobSize = 1048576
        oTransformation.TransformPhases = 4
        
        Set oColumn = oTransformation.DestinationColumns.New("1099s", 1)
            oColumn.Name = "1099s"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 1
            oColumn.DataType = 130
            oColumn.Precision = 0
            oColumn.NumericScale = 0
            oColumn.Nullable = True
            
        oTransformation.DestinationColumns.Add oColumn
        Set oColumn = Nothing

    Set oTransProps = oTransformation.TransformServerProperties

        oTransProps("Text") = "'**********************************************************************" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'  Visual Basic Transformation Script" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'************************************************************************" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'  Copy each source column to the destination column" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "Function Main()" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "   DTSDestination(""1099s"") = ""Y""" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "   Main = DTSTransformStat_OK" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "End Function"
        oTransProps("Language") = "VBScript"
        oTransProps("FunctionEntry") = "Main"
        
    Set oTransProps = Nothing

    oCustomTask1.Transformations.Add oTransformation
    Set oTransformation = Nothing

End Sub

Public Sub oCustomTask1_Trans_Sub13(ByVal oCustomTask1 As Object)

    Dim oTransformation As DTS.Transformation2
    Dim oTransProps As DTS.Properties
    Dim oColumn As DTS.Column
    Set oTransformation = oCustomTask1.Transformations.New("DTSPump.DataPumpTransformScript")
        oTransformation.Name = "DTSTransformation__16"
        oTransformation.TransformFlags = 63
        oTransformation.ForceSourceBlobsBuffered = 0
        oTransformation.ForceBlobsInMemory = False
        oTransformation.InMemoryBlobSize = 1048576
        oTransformation.TransformPhases = 4
        
        Set oColumn = oTransformation.DestinationColumns.New("Status", 1)
            oColumn.Name = "Status"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 1
            oColumn.DataType = 130
            oColumn.Precision = 0
            oColumn.NumericScale = 0
            oColumn.Nullable = True
            
        oTransformation.DestinationColumns.Add oColumn
        Set oColumn = Nothing

    Set oTransProps = oTransformation.TransformServerProperties

        oTransProps("Text") = "'**********************************************************************" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'  Visual Basic Transformation Script" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'************************************************************************" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'  Copy each source column to the destination column" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "Function Main()" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "   DTSDestination(""Status"") = ""A""" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "   Main = DTSTransformStat_OK" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "End Function"
        oTransProps("Language") = "VBScript"
        oTransProps("FunctionEntry") = "Main"
        
    Set oTransProps = Nothing

    oCustomTask1.Transformations.Add oTransformation
    Set oTransformation = Nothing

End Sub

Public Sub oCustomTask1_Trans_Sub14(ByVal oCustomTask1 As Object)

    Dim oTransformation As DTS.Transformation2
    Dim oTransProps As DTS.Properties
    Dim oColumn As DTS.Column
    Set oTransformation = oCustomTask1.Transformations.New("DTSPump.DataPumpTransformScript")
        oTransformation.Name = "DTSTransformation__18"
        oTransformation.TransformFlags = 63
        oTransformation.ForceSourceBlobsBuffered = 0
        oTransformation.ForceBlobsInMemory = False
        oTransformation.InMemoryBlobSize = 1048576
        oTransformation.TransformPhases = 4
        
        Set oColumn = oTransformation.DestinationColumns.New("Comment1", 1)
            oColumn.Name = "Comment1"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 60
            oColumn.DataType = 130
            oColumn.Precision = 0
            oColumn.NumericScale = 0
            oColumn.Nullable = True
            
        oTransformation.DestinationColumns.Add oColumn
        Set oColumn = Nothing

    Set oTransProps = oTransformation.TransformServerProperties

        oTransProps("Text") = "'**********************************************************************" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'  Visual Basic Transformation Script" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'************************************************************************" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'  Copy each source column to the destination column" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "Function Main()" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "   DTSDestination(""Comment1"") = ""SURE HIT AUTO LOAD""" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "   Main = DTSTransformStat_OK" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "End Function"
        oTransProps("Language") = "VBScript"
        oTransProps("FunctionEntry") = "Main"
        
    Set oTransProps = Nothing

    oCustomTask1.Transformations.Add oTransformation
    Set oTransformation = Nothing

End Sub

Public Sub oCustomTask1_Trans_Sub15(ByVal oCustomTask1 As Object)

    Dim oTransformation As DTS.Transformation2
    Dim oTransProps As DTS.Properties
    Dim oColumn As DTS.Column
    Set oTransformation = oCustomTask1.Transformations.New("DTSPump.DataPumpTransformScript")
        oTransformation.Name = "DTSTransformation__19"
        oTransformation.TransformFlags = 63
        oTransformation.ForceSourceBlobsBuffered = 0
        oTransformation.ForceBlobsInMemory = False
        oTransformation.InMemoryBlobSize = 1048576
        oTransformation.TransformPhases = 4
        
        Set oColumn = oTransformation.DestinationColumns.New("Input", 1)
            oColumn.Name = "Input"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 1
            oColumn.DataType = 130
            oColumn.Precision = 0
            oColumn.NumericScale = 0
            oColumn.Nullable = True
            
        oTransformation.DestinationColumns.Add oColumn
        Set oColumn = Nothing

    Set oTransProps = oTransformation.TransformServerProperties

        oTransProps("Text") = "'**********************************************************************" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'  Visual Basic Transformation Script" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'************************************************************************" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'  Copy each source column to the destination column" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "Function Main()" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "   DTSDestination(""Input"") = ""P""" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "   Main = DTSTransformStat_OK" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "End Function"
        oTransProps("Language") = "VBScript"
        oTransProps("FunctionEntry") = "Main"
        
    Set oTransProps = Nothing

    oCustomTask1.Transformations.Add oTransformation
    Set oTransformation = Nothing

End Sub

Public Sub oCustomTask1_Trans_Sub16(ByVal oCustomTask1 As Object)

    Dim oTransformation As DTS.Transformation2
    Dim oTransProps As DTS.Properties
    Dim oColumn As DTS.Column
    Set oTransformation = oCustomTask1.Transformations.New("DTSPump.DataPumpTransformScript")
        oTransformation.Name = "DTSTransformation__20"
        oTransformation.TransformFlags = 63
        oTransformation.ForceSourceBlobsBuffered = 0
        oTransformation.ForceBlobsInMemory = False
        oTransformation.InMemoryBlobSize = 1048576
        oTransformation.TransformPhases = 4
        
        Set oColumn = oTransformation.DestinationColumns.New("Output", 1)
            oColumn.Name = "Output"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 1
            oColumn.DataType = 130
            oColumn.Precision = 0
            oColumn.NumericScale = 0
            oColumn.Nullable = True
            
        oTransformation.DestinationColumns.Add oColumn
        Set oColumn = Nothing

    Set oTransProps = oTransformation.TransformServerProperties

        oTransProps("Text") = "'**********************************************************************" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'  Visual Basic Transformation Script" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'************************************************************************" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'  Copy each source column to the destination column" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "Function Main()" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "   DTSDestination(""Output"") = ""P""" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "   Main = DTSTransformStat_OK" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "End Function"
        oTransProps("Language") = "VBScript"
        oTransProps("FunctionEntry") = "Main"
        
    Set oTransProps = Nothing

    oCustomTask1.Transformations.Add oTransformation
    Set oTransformation = Nothing

End Sub

Public Sub oCustomTask1_Trans_Sub17(ByVal oCustomTask1 As Object)

    Dim oTransformation As DTS.Transformation2
    Dim oTransProps As DTS.Properties
    Dim oColumn As DTS.Column
    Set oTransformation = oCustomTask1.Transformations.New("DTSPump.DataPumpTransformScript")
        oTransformation.Name = "DTSTransformation__21"
        oTransformation.TransformFlags = 63
        oTransformation.ForceSourceBlobsBuffered = 0
        oTransformation.ForceBlobsInMemory = False
        oTransformation.InMemoryBlobSize = 1048576
        oTransformation.TransformPhases = 4
        
        Set oColumn = oTransformation.SourceColumns.New("Effective_Date", 1)
            oColumn.Name = "Effective_Date"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 50
            oColumn.DataType = 130
            oColumn.Precision = 0
            oColumn.NumericScale = 0
            oColumn.Nullable = True
            
        oTransformation.SourceColumns.Add oColumn
        Set oColumn = Nothing

        Set oColumn = oTransformation.DestinationColumns.New("Eff Date", 1)
            oColumn.Name = "Eff Date"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 8
            oColumn.DataType = 130
            oColumn.Precision = 0
            oColumn.NumericScale = 0
            oColumn.Nullable = True
            
        oTransformation.DestinationColumns.Add oColumn
        Set oColumn = Nothing

    Set oTransProps = oTransformation.TransformServerProperties

        oTransProps("Text") = "'**********************************************************************" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'  Visual Basic Transformation Script" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'************************************************************************" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'  Copy each source column to the destination column" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "Function Main()" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "if DTSSource(""Effective_Date"") = ""99999999""  then" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "           DTSDestination(""Eff Date"" )= ""20010101""" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "else" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "           DTSDestination(""Eff Date"") = DTSSource(""Effective_Date"")" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "end if" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "   Main = DTSTransformStat_OK" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "End Function"
        oTransProps("Language") = "VBScript"
        oTransProps("FunctionEntry") = "Main"
        
    Set oTransProps = Nothing

    oCustomTask1.Transformations.Add oTransformation
    Set oTransformation = Nothing

End Sub

Public Sub oCustomTask1_Trans_Sub18(ByVal oCustomTask1 As Object)

    Dim oTransformation As DTS.Transformation2
    Dim oTransProps As DTS.Properties
    Dim oColumn As DTS.Column
    Set oTransformation = oCustomTask1.Transformations.New("DTSPump.DataPumpTransformScript")
        oTransformation.Name = "DTSTransformation__23"
        oTransformation.TransformFlags = 63
        oTransformation.ForceSourceBlobsBuffered = 0
        oTransformation.ForceBlobsInMemory = False
        oTransformation.InMemoryBlobSize = 1048576
        oTransformation.TransformPhases = 4
        
        Set oColumn = oTransformation.DestinationColumns.New("Pricing", 1)
            oColumn.Name = "Pricing"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 1
            oColumn.DataType = 130
            oColumn.Precision = 0
            oColumn.NumericScale = 0
            oColumn.Nullable = True
            
        oTransformation.DestinationColumns.Add oColumn
        Set oColumn = Nothing

    Set oTransProps = oTransformation.TransformServerProperties

        oTransProps("Text") = "'**********************************************************************" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'  Visual Basic Transformation Script" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'************************************************************************" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'  Copy each source column to the destination column" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "Function Main()" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "   DTSDestination(""Pricing"") = ""X""" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "   Main = DTSTransformStat_OK" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "End Function"
        oTransProps("Language") = "VBScript"
        oTransProps("FunctionEntry") = "Main"
        
    Set oTransProps = Nothing

    oCustomTask1.Transformations.Add oTransformation
    Set oTransformation = Nothing

End Sub

Public Sub oCustomTask1_Trans_Sub19(ByVal oCustomTask1 As Object)

    Dim oTransformation As DTS.Transformation2
    Dim oTransProps As DTS.Properties
    Dim oColumn As DTS.Column
    Set oTransformation = oCustomTask1.Transformations.New("DTSPump.DataPumpTransformScript")
        oTransformation.Name = "DTSTransformation__24"
        oTransformation.TransformFlags = 63
        oTransformation.ForceSourceBlobsBuffered = 0
        oTransformation.ForceBlobsInMemory = False
        oTransformation.InMemoryBlobSize = 1048576
        oTransformation.TransformPhases = 4
        
        Set oColumn = oTransformation.DestinationColumns.New("Dis Type", 1)
            oColumn.Name = "Dis Type"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 1
            oColumn.DataType = 130
            oColumn.Precision = 0
            oColumn.NumericScale = 0
            oColumn.Nullable = True
            
        oTransformation.DestinationColumns.Add oColumn
        Set oColumn = Nothing

    Set oTransProps = oTransformation.TransformServerProperties

        oTransProps("Text") = "'**********************************************************************" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'  Visual Basic Transformation Script" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'************************************************************************" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'  Copy each source column to the destination column" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "Function Main()" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "   DTSDestination(""Dis Type"") = ""N""" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "   Main = DTSTransformStat_OK" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "End Function"
        oTransProps("Language") = "VBScript"
        oTransProps("FunctionEntry") = "Main"
        
    Set oTransProps = Nothing

    oCustomTask1.Transformations.Add oTransformation
    Set oTransformation = Nothing

End Sub

Public Sub oCustomTask1_Trans_Sub20(ByVal oCustomTask1 As Object)

    Dim oTransformation As DTS.Transformation2
    Dim oTransProps As DTS.Properties
    Dim oColumn As DTS.Column
    Set oTransformation = oCustomTask1.Transformations.New("DTSPump.DataPumpTransformScript")
        oTransformation.Name = "DTSTransformation__25"
        oTransformation.TransformFlags = 63
        oTransformation.ForceSourceBlobsBuffered = 0
        oTransformation.ForceBlobsInMemory = False
        oTransformation.InMemoryBlobSize = 1048576
        oTransformation.TransformPhases = 4
        
        Set oColumn = oTransformation.DestinationColumns.New("PCP Status", 1)
            oColumn.Name = "PCP Status"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 1
            oColumn.DataType = 130
            oColumn.Precision = 0
            oColumn.NumericScale = 0
            oColumn.Nullable = True
            
        oTransformation.DestinationColumns.Add oColumn
        Set oColumn = Nothing

    Set oTransProps = oTransformation.TransformServerProperties

        oTransProps("Text") = "'**********************************************************************" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'  Visual Basic Transformation Script" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'************************************************************************" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'  Copy each source column to the destination column" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "Function Main()" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "   DTSDestination(""PCP Status"") = ""N""" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "   Main = DTSTransformStat_OK" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "End Function"
        oTransProps("Language") = "VBScript"
        oTransProps("FunctionEntry") = "Main"
        
    Set oTransProps = Nothing

    oCustomTask1.Transformations.Add oTransformation
    Set oTransformation = Nothing

End Sub

Public Sub oCustomTask1_Trans_Sub21(ByVal oCustomTask1 As Object)

    Dim oTransformation As DTS.Transformation2
    Dim oTransProps As DTS.Properties
    Dim oColumn As DTS.Column
    Set oTransformation = oCustomTask1.Transformations.New("DTSPump.DataPumpTransformScript")
        oTransformation.Name = "DTSTransformation__26"
        oTransformation.TransformFlags = 63
        oTransformation.ForceSourceBlobsBuffered = 0
        oTransformation.ForceBlobsInMemory = False
        oTransformation.InMemoryBlobSize = 1048576
        oTransformation.TransformPhases = 4
        
        Set oColumn = oTransformation.DestinationColumns.New("Referreal Status", 1)
            oColumn.Name = "Referreal Status"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 1
            oColumn.DataType = 130
            oColumn.Precision = 0
            oColumn.NumericScale = 0
            oColumn.Nullable = True
            
        oTransformation.DestinationColumns.Add oColumn
        Set oColumn = Nothing

    Set oTransProps = oTransformation.TransformServerProperties

        oTransProps("Text") = "'**********************************************************************" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'  Visual Basic Transformation Script" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'************************************************************************" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'  Copy each source column to the destination column" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "Function Main()" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "   DTSDestination(""Referreal Status"") = ""N""" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "   Main = DTSTransformStat_OK" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "End Function"
        oTransProps("Language") = "VBScript"
        oTransProps("FunctionEntry") = "Main"
        
    Set oTransProps = Nothing

    oCustomTask1.Transformations.Add oTransformation
    Set oTransformation = Nothing

End Sub

Public Sub oCustomTask1_Trans_Sub22(ByVal oCustomTask1 As Object)

    Dim oTransformation As DTS.Transformation2
    Dim oTransProps As DTS.Properties
    Dim oColumn As DTS.Column
    Set oTransformation = oCustomTask1.Transformations.New("DTSPump.DataPumpTransformScript")
        oTransformation.Name = "DTSTransformation__27"
        oTransformation.TransformFlags = 63
        oTransformation.ForceSourceBlobsBuffered = 0
        oTransformation.ForceBlobsInMemory = False
        oTransformation.InMemoryBlobSize = 1048576
        oTransformation.TransformPhases = 4
        
        Set oColumn = oTransformation.DestinationColumns.New("Dis Rate", 1)
            oColumn.Name = "Dis Rate"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 7
            oColumn.DataType = 130
            oColumn.Precision = 0
            oColumn.NumericScale = 0
            oColumn.Nullable = True
            
        oTransformation.DestinationColumns.Add oColumn
        Set oColumn = Nothing

    Set oTransProps = oTransformation.TransformServerProperties

        oTransProps("Text") = "'**********************************************************************" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'  Visual Basic Transformation Script" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'************************************************************************" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'  Copy each source column to the destination column" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "Function Main()" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "   DTSDestination(""Dis Rate"") = ""0.00""" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "   Main = DTSTransformStat_OK" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "End Function"
        oTransProps("Language") = "VBScript"
        oTransProps("FunctionEntry") = "Main"
        
    Set oTransProps = Nothing

    oCustomTask1.Transformations.Add oTransformation
    Set oTransformation = Nothing

End Sub

Public Sub oCustomTask1_Trans_Sub23(ByVal oCustomTask1 As Object)

    Dim oTransformation As DTS.Transformation2
    Dim oTransProps As DTS.Properties
    Dim oColumn As DTS.Column
    Set oTransformation = oCustomTask1.Transformations.New("DTSPump.DataPumpTransformScript")
        oTransformation.Name = "DTSTransformation__28"
        oTransformation.TransformFlags = 63
        oTransformation.ForceSourceBlobsBuffered = 0
        oTransformation.ForceBlobsInMemory = False
        oTransformation.InMemoryBlobSize = 1048576
        oTransformation.TransformPhases = 4
        
        Set oColumn = oTransformation.DestinationColumns.New("Witthold Type", 1)
            oColumn.Name = "Witthold Type"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 1
            oColumn.DataType = 130
            oColumn.Precision = 0
            oColumn.NumericScale = 0
            oColumn.Nullable = True
            
        oTransformation.DestinationColumns.Add oColumn
        Set oColumn = Nothing

    Set oTransProps = oTransformation.TransformServerProperties

        oTransProps("Text") = "'**********************************************************************" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'  Visual Basic Transformation Script" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'************************************************************************" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'  Copy each source column to the destination column" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "Function Main()" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "   DTSDestination(""Witthold Type"") = ""N""" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "   Main = DTSTransformStat_OK" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "End Function"
        oTransProps("Language") = "VBScript"
        oTransProps("FunctionEntry") = "Main"
        
    Set oTransProps = Nothing

    oCustomTask1.Transformations.Add oTransformation
    Set oTransformation = Nothing

End Sub

Public Sub oCustomTask1_Trans_Sub24(ByVal oCustomTask1 As Object)

    Dim oTransformation As DTS.Transformation2
    Dim oTransProps As DTS.Properties
    Dim oColumn As DTS.Column
    Set oTransformation = oCustomTask1.Transformations.New("DTSPump.DataPumpTransformScript")
        oTransformation.Name = "DTSTransformation__29"
        oTransformation.TransformFlags = 63
        oTransformation.ForceSourceBlobsBuffered = 0
        oTransformation.ForceBlobsInMemory = False
        oTransformation.InMemoryBlobSize = 1048576
        oTransformation.TransformPhases = 4
        
        Set oColumn = oTransformation.DestinationColumns.New("Witthoild Amt", 1)
            oColumn.Name = "Witthoild Amt"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 8
            oColumn.DataType = 130
            oColumn.Precision = 0
            oColumn.NumericScale = 0
            oColumn.Nullable = True
            
        oTransformation.DestinationColumns.Add oColumn
        Set oColumn = Nothing

    Set oTransProps = oTransformation.TransformServerProperties

        oTransProps("Text") = "'**********************************************************************" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'  Visual Basic Transformation Script" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'************************************************************************" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'  Copy each source column to the destination column" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "Function Main()" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "   DTSDestination(""Witthoild Amt"") = ""0.00""" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "   Main = DTSTransformStat_OK" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "End Function"
        oTransProps("Language") = "VBScript"
        oTransProps("FunctionEntry") = "Main"
        
    Set oTransProps = Nothing

    oCustomTask1.Transformations.Add oTransformation
    Set oTransformation = Nothing

End Sub

Public Sub oCustomTask1_Trans_Sub25(ByVal oCustomTask1 As Object)

    Dim oTransformation As DTS.Transformation2
    Dim oTransProps As DTS.Properties
    Dim oColumn As DTS.Column
    Set oTransformation = oCustomTask1.Transformations.New("DTSPump.DataPumpTransformScript")
        oTransformation.Name = "DTSTransformation__30"
        oTransformation.TransformFlags = 63
        oTransformation.ForceSourceBlobsBuffered = 0
        oTransformation.ForceBlobsInMemory = False
        oTransformation.InMemoryBlobSize = 1048576
        oTransformation.TransformPhases = 4
        
        Set oColumn = oTransformation.DestinationColumns.New("Auto Exception", 1)
            oColumn.Name = "Auto Exception"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 1
            oColumn.DataType = 130
            oColumn.Precision = 0
            oColumn.NumericScale = 0
            oColumn.Nullable = True
            
        oTransformation.DestinationColumns.Add oColumn
        Set oColumn = Nothing

    Set oTransProps = oTransformation.TransformServerProperties

        oTransProps("Text") = "'**********************************************************************" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'  Visual Basic Transformation Script" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'************************************************************************" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'  Copy each source column to the destination column" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "Function Main()" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "   DTSDestination(""Auto Exception"") = ""N""" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "   Main = DTSTransformStat_OK" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "End Function"
        oTransProps("Language") = "VBScript"
        oTransProps("FunctionEntry") = "Main"
        
    Set oTransProps = Nothing

    oCustomTask1.Transformations.Add oTransformation
    Set oTransformation = Nothing

End Sub

Public Sub oCustomTask1_Trans_Sub26(ByVal oCustomTask1 As Object)

    Dim oTransformation As DTS.Transformation2
    Dim oTransProps As DTS.Properties
    Dim oColumn As DTS.Column
    Set oTransformation = oCustomTask1.Transformations.New("DTSPump.DataPumpTransformCopy")
        oTransformation.Name = "DTSTransformation__31"
        oTransformation.TransformFlags = 63
        oTransformation.ForceSourceBlobsBuffered = 0
        oTransformation.ForceBlobsInMemory = False
        oTransformation.InMemoryBlobSize = 1048576
        oTransformation.TransformPhases = 4
        
        Set oColumn = oTransformation.SourceColumns.New("BLI_ID", 1)
            oColumn.Name = "BLI_ID"
            oColumn.Ordinal = 1
            oColumn.Flags = 0
            oColumn.Size = 0
            oColumn.DataType = 0
            oColumn.Precision = 0
            oColumn.NumericScale = 0
            oColumn.Nullable = True
            
        oTransformation.SourceColumns.Add oColumn
        Set oColumn = Nothing

        Set oColumn = oTransformation.DestinationColumns.New("Prov Id", 1)
            oColumn.Name = "Prov Id"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 20
            oColumn.DataType = 130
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

Public Sub oCustomTask1_Trans_Sub27(ByVal oCustomTask1 As Object)

    Dim oTransformation As DTS.Transformation2
    Dim oTransProps As DTS.Properties
    Dim oColumn As DTS.Column
    Set oTransformation = oCustomTask1.Transformations.New("DTSPump.DataPumpTransformScript")
        oTransformation.Name = "DTSTransformation__22"
        oTransformation.TransformFlags = 63
        oTransformation.ForceSourceBlobsBuffered = 0
        oTransformation.ForceBlobsInMemory = False
        oTransformation.InMemoryBlobSize = 1048576
        oTransformation.TransformPhases = 4
        
        Set oColumn = oTransformation.SourceColumns.New("Termination_Date", 1)
            oColumn.Name = "Termination_Date"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 50
            oColumn.DataType = 130
            oColumn.Precision = 0
            oColumn.NumericScale = 0
            oColumn.Nullable = True
            
        oTransformation.SourceColumns.Add oColumn
        Set oColumn = Nothing

        Set oColumn = oTransformation.DestinationColumns.New("Trm Date", 1)
            oColumn.Name = "Trm Date"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 8
            oColumn.DataType = 130
            oColumn.Precision = 0
            oColumn.NumericScale = 0
            oColumn.Nullable = True
            
        oTransformation.DestinationColumns.Add oColumn
        Set oColumn = Nothing

    Set oTransProps = oTransformation.TransformServerProperties

        oTransProps("Text") = "'**********************************************************************" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'  Visual Basic Transformation Script" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'************************************************************************" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'  Copy each source column to the destination column" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "Function Main()" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "if DTSSource(""Termination_Date"") =""99999999""  then" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "         DTSDestination(""Trm Date"") =""""" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "else" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "   DTSDestination(""Trm Date"") = DTSSource(""Termination_Date"")" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "end if" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "   Main = DTSTransformStat_OK" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "End Function"
        oTransProps("Language") = "VBScript"
        oTransProps("FunctionEntry") = "Main"
        
    Set oTransProps = Nothing

    oCustomTask1.Transformations.Add oTransformation
    Set oTransformation = Nothing

End Sub

Public Sub oCustomTask1_Trans_Sub28(ByVal oCustomTask1 As Object)

    Dim oTransformation As DTS.Transformation2
    Dim oTransProps As DTS.Properties
    Dim oColumn As DTS.Column
    Set oTransformation = oCustomTask1.Transformations.New("DTSPump.DataPumpTransformCopy")
        oTransformation.Name = "DTSTransformation__32"
        oTransformation.TransformFlags = 63
        oTransformation.ForceSourceBlobsBuffered = 0
        oTransformation.ForceBlobsInMemory = False
        oTransformation.InMemoryBlobSize = 1048576
        oTransformation.TransformPhases = 4
        
        Set oColumn = oTransformation.SourceColumns.New("PPO_Code", 1)
            oColumn.Name = "PPO_Code"
            oColumn.Ordinal = 1
            oColumn.Flags = 0
            oColumn.Size = 0
            oColumn.DataType = 0
            oColumn.Precision = 0
            oColumn.NumericScale = 0
            oColumn.Nullable = True
            
        oTransformation.SourceColumns.Add oColumn
        Set oColumn = Nothing

        Set oColumn = oTransformation.DestinationColumns.New("PPO", 1)
            oColumn.Name = "PPO"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 5
            oColumn.DataType = 130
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

Public Sub oCustomTask1_Trans_Sub29(ByVal oCustomTask1 As Object)

    Dim oTransformation As DTS.Transformation2
    Dim oTransProps As DTS.Properties
    Dim oColumn As DTS.Column
    Set oTransformation = oCustomTask1.Transformations.New("DTSPump.DataPumpTransformScript")
        oTransformation.Name = "DTSTransformation__7"
        oTransformation.TransformFlags = 63
        oTransformation.ForceSourceBlobsBuffered = 0
        oTransformation.ForceBlobsInMemory = False
        oTransformation.InMemoryBlobSize = 1048576
        oTransformation.TransformPhases = 4
        
        Set oColumn = oTransformation.SourceColumns.New("ZP4_Addr1", 1)
            oColumn.Name = "ZP4_Addr1"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 80
            oColumn.DataType = 130
            oColumn.Precision = 0
            oColumn.NumericScale = 0
            oColumn.Nullable = True
            
        oTransformation.SourceColumns.Add oColumn
        Set oColumn = Nothing

        Set oColumn = oTransformation.DestinationColumns.New("Addr1", 1)
            oColumn.Name = "Addr1"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 30
            oColumn.DataType = 130
            oColumn.Precision = 0
            oColumn.NumericScale = 0
            oColumn.Nullable = True
            
        oTransformation.DestinationColumns.Add oColumn
        Set oColumn = Nothing

    Set oTransProps = oTransformation.TransformServerProperties

        oTransProps("Text") = "'**********************************************************************" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'  Visual Basic Transformation Script" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'************************************************************************" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'  Copy each source column to the destination column" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "Function Main()" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "   DTSDestination(""Addr1"") = UCASE(DTSSource(""ZP4_Addr1""))" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "   Main = DTSTransformStat_OK" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "End Function"
        oTransProps("Language") = "VBScript"
        oTransProps("FunctionEntry") = "Main"
        
    Set oTransProps = Nothing

    oCustomTask1.Transformations.Add oTransformation
    Set oTransformation = Nothing

End Sub

Public Sub oCustomTask1_Trans_Sub30(ByVal oCustomTask1 As Object)

    Dim oTransformation As DTS.Transformation2
    Dim oTransProps As DTS.Properties
    Dim oColumn As DTS.Column
    Set oTransformation = oCustomTask1.Transformations.New("DTSPump.DataPumpTransformScript")
        oTransformation.Name = "DTSTransformation__8"
        oTransformation.TransformFlags = 63
        oTransformation.ForceSourceBlobsBuffered = 0
        oTransformation.ForceBlobsInMemory = False
        oTransformation.InMemoryBlobSize = 1048576
        oTransformation.TransformPhases = 4
        
        Set oColumn = oTransformation.SourceColumns.New("ZP4_Addr2", 1)
            oColumn.Name = "ZP4_Addr2"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 50
            oColumn.DataType = 130
            oColumn.Precision = 0
            oColumn.NumericScale = 0
            oColumn.Nullable = True
            
        oTransformation.SourceColumns.Add oColumn
        Set oColumn = Nothing

        Set oColumn = oTransformation.DestinationColumns.New("Addr2", 1)
            oColumn.Name = "Addr2"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 30
            oColumn.DataType = 130
            oColumn.Precision = 0
            oColumn.NumericScale = 0
            oColumn.Nullable = True
            
        oTransformation.DestinationColumns.Add oColumn
        Set oColumn = Nothing

    Set oTransProps = oTransformation.TransformServerProperties

        oTransProps("Text") = "'**********************************************************************" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'  Visual Basic Transformation Script" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'************************************************************************" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'  Copy each source column to the destination column" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "Function Main()" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "   DTSDestination(""Addr2"") = UCASE(DTSSource(""ZP4_Addr2""))" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "   Main = DTSTransformStat_OK" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "End Function"
        oTransProps("Language") = "VBScript"
        oTransProps("FunctionEntry") = "Main"
        
    Set oTransProps = Nothing

    oCustomTask1.Transformations.Add oTransformation
    Set oTransformation = Nothing

End Sub

Public Sub oCustomTask1_Trans_Sub31(ByVal oCustomTask1 As Object)

    Dim oTransformation As DTS.Transformation2
    Dim oTransProps As DTS.Properties
    Dim oColumn As DTS.Column
    Set oTransformation = oCustomTask1.Transformations.New("DTSPump.DataPumpTransformScript")
        oTransformation.Name = "DTSTransformation__9"
        oTransformation.TransformFlags = 63
        oTransformation.ForceSourceBlobsBuffered = 0
        oTransformation.ForceBlobsInMemory = False
        oTransformation.InMemoryBlobSize = 1048576
        oTransformation.TransformPhases = 4
        
        Set oColumn = oTransformation.SourceColumns.New("ZP4_City", 1)
            oColumn.Name = "ZP4_City"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 25
            oColumn.DataType = 130
            oColumn.Precision = 0
            oColumn.NumericScale = 0
            oColumn.Nullable = True
            
        oTransformation.SourceColumns.Add oColumn
        Set oColumn = Nothing

        Set oColumn = oTransformation.DestinationColumns.New("City", 1)
            oColumn.Name = "City"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 25
            oColumn.DataType = 130
            oColumn.Precision = 0
            oColumn.NumericScale = 0
            oColumn.Nullable = True
            
        oTransformation.DestinationColumns.Add oColumn
        Set oColumn = Nothing

    Set oTransProps = oTransformation.TransformServerProperties

        oTransProps("Text") = "'**********************************************************************" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'  Visual Basic Transformation Script" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'************************************************************************" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'  Copy each source column to the destination column" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "Function Main()" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "   DTSDestination(""City"") = UCASE(DTSSource(""ZP4_City""))" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "   Main = DTSTransformStat_OK" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "End Function"
        oTransProps("Language") = "VBScript"
        oTransProps("FunctionEntry") = "Main"
        
    Set oTransProps = Nothing

    oCustomTask1.Transformations.Add oTransformation
    Set oTransformation = Nothing

End Sub

Public Sub oCustomTask1_Trans_Sub32(ByVal oCustomTask1 As Object)

    Dim oTransformation As DTS.Transformation2
    Dim oTransProps As DTS.Properties
    Dim oColumn As DTS.Column
    Set oTransformation = oCustomTask1.Transformations.New("DTSPump.DataPumpTransformScript")
        oTransformation.Name = "DTSTransformation__33"
        oTransformation.TransformFlags = 63
        oTransformation.ForceSourceBlobsBuffered = 0
        oTransformation.ForceBlobsInMemory = False
        oTransformation.InMemoryBlobSize = 1048576
        oTransformation.TransformPhases = 4
        
        Set oColumn = oTransformation.DestinationColumns.New("Prov Type", 1)
            oColumn.Name = "Prov Type"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 1
            oColumn.DataType = 130
            oColumn.Precision = 0
            oColumn.NumericScale = 0
            oColumn.Nullable = True
            
        oTransformation.DestinationColumns.Add oColumn
        Set oColumn = Nothing

    Set oTransProps = oTransformation.TransformServerProperties

        oTransProps("Text") = "'**********************************************************************" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'  Visual Basic Transformation Script" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'************************************************************************" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "'  Copy each source column to the destination column" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "Function Main()" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "   " & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "           DTSDestination(""Prov Type"") = ""P""" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "          Main = DTSTransformStat_OK" & vbCrLf
        oTransProps("Text") = oTransProps("Text") & "End Function"
        oTransProps("Language") = "VBScript"
        oTransProps("FunctionEntry") = "Main"
        
    Set oTransProps = Nothing

    oCustomTask1.Transformations.Add oTransformation
    Set oTransformation = Nothing

End Sub

Public Sub oCustomTask1_Trans_Sub33(ByVal oCustomTask1 As Object)

    Dim oTransformation As DTS.Transformation2
    Dim oTransProps As DTS.Properties
    Dim oColumn As DTS.Column
    Set oTransformation = oCustomTask1.Transformations.New("DTSPump.DataPumpTransformCopy")
        oTransformation.Name = "DTSTransformation__34"
        oTransformation.TransformFlags = 63
        oTransformation.ForceSourceBlobsBuffered = 0
        oTransformation.ForceBlobsInMemory = False
        oTransformation.InMemoryBlobSize = 1048576
        oTransformation.TransformPhases = 4
        
        Set oColumn = oTransformation.SourceColumns.New("Tel_Number", 1)
            oColumn.Name = "Tel_Number"
            oColumn.Ordinal = 1
            oColumn.Flags = 0
            oColumn.Size = 0
            oColumn.DataType = 0
            oColumn.Precision = 0
            oColumn.NumericScale = 0
            oColumn.Nullable = True
            
        oTransformation.SourceColumns.Add oColumn
        Set oColumn = Nothing

        Set oColumn = oTransformation.DestinationColumns.New("Phone", 1)
            oColumn.Name = "Phone"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 10
            oColumn.DataType = 130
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

Public Sub oCustomTask1_Trans_Sub34(ByVal oCustomTask1 As Object)

    Dim oTransformation As DTS.Transformation2
    Dim oTransProps As DTS.Properties
    Dim oColumn As DTS.Column
    Set oTransformation = oCustomTask1.Transformations.New("DTSPump.DataPumpTransformCopy")
        oTransformation.Name = "DTSTransformation__17"
        oTransformation.TransformFlags = 63
        oTransformation.ForceSourceBlobsBuffered = 0
        oTransformation.ForceBlobsInMemory = False
        oTransformation.InMemoryBlobSize = 1048576
        oTransformation.TransformPhases = 4
        
        Set oColumn = oTransformation.SourceColumns.New("82_Type", 1)
            oColumn.Name = "82_Type"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 50
            oColumn.DataType = 130
            oColumn.Precision = 0
            oColumn.NumericScale = 0
            oColumn.Nullable = True
            
        oTransformation.SourceColumns.Add oColumn
        Set oColumn = Nothing

        Set oColumn = oTransformation.DestinationColumns.New("Off/Hos", 1)
            oColumn.Name = "Off/Hos"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 1
            oColumn.DataType = 130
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

Public Sub oCustomTask1_Trans_Sub35(ByVal oCustomTask1 As Object)

    Dim oTransformation As DTS.Transformation2
    Dim oTransProps As DTS.Properties
    Dim oColumn As DTS.Column
    Set oTransformation = oCustomTask1.Transformations.New("DTSPump.DataPumpTransformCopy")
        oTransformation.Name = "DTSTransformation__35"
        oTransformation.TransformFlags = 63
        oTransformation.ForceSourceBlobsBuffered = 0
        oTransformation.ForceBlobsInMemory = False
        oTransformation.InMemoryBlobSize = 1048576
        oTransformation.TransformPhases = 4
        
        Set oColumn = oTransformation.SourceColumns.New("ZP4_County", 1)
            oColumn.Name = "ZP4_County"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 20
            oColumn.DataType = 129
            oColumn.Precision = 0
            oColumn.NumericScale = 0
            oColumn.Nullable = True
            
        oTransformation.SourceColumns.Add oColumn
        Set oColumn = Nothing

        Set oColumn = oTransformation.DestinationColumns.New("County", 1)
            oColumn.Name = "County"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 20
            oColumn.DataType = 130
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

Public Sub oCustomTask1_Trans_Sub36(ByVal oCustomTask1 As Object)

    Dim oTransformation As DTS.Transformation2
    Dim oTransProps As DTS.Properties
    Dim oColumn As DTS.Column
    Set oTransformation = oCustomTask1.Transformations.New("DTSPump.DataPumpTransformCopy")
        oTransformation.Name = "DTSTransformation__36"
        oTransformation.TransformFlags = 63
        oTransformation.ForceSourceBlobsBuffered = 0
        oTransformation.ForceBlobsInMemory = False
        oTransformation.InMemoryBlobSize = 1048576
        oTransformation.TransformPhases = 4
        
        Set oColumn = oTransformation.SourceColumns.New("Pay_To", 1)
            oColumn.Name = "Pay_To"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 8
            oColumn.DataType = 130
            oColumn.Precision = 0
            oColumn.NumericScale = 0
            oColumn.Nullable = True
            
        oTransformation.SourceColumns.Add oColumn
        Set oColumn = Nothing

        Set oColumn = oTransformation.DestinationColumns.New("Pay_To", 1)
            oColumn.Name = "Pay_To"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 8
            oColumn.DataType = 130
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

Public Sub oCustomTask1_Trans_Sub37(ByVal oCustomTask1 As Object)

    Dim oTransformation As DTS.Transformation2
    Dim oTransProps As DTS.Properties
    Dim oColumn As DTS.Column
    Set oTransformation = oCustomTask1.Transformations.New("DTSPump.DataPumpTransformCopy")
        oTransformation.Name = "DTSTransformation__37"
        oTransformation.TransformFlags = 63
        oTransformation.ForceSourceBlobsBuffered = 0
        oTransformation.ForceBlobsInMemory = False
        oTransformation.InMemoryBlobSize = 1048576
        oTransformation.TransformPhases = 4
        
        Set oColumn = oTransformation.SourceColumns.New("NPI", 1)
            oColumn.Name = "NPI"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 10
            oColumn.DataType = 130
            oColumn.Precision = 0
            oColumn.NumericScale = 0
            oColumn.Nullable = True
            
        oTransformation.SourceColumns.Add oColumn
        Set oColumn = Nothing

        Set oColumn = oTransformation.DestinationColumns.New("NPInum", 1)
            oColumn.Name = "NPInum"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 10
            oColumn.DataType = 130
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
Public Sub oCustomTask1_Trans_Sub38(ByVal oCustomTask1 As Object)

    Dim oTransformation As DTS.Transformation2
    Dim oTransProps As DTS.Properties
    Dim oColumn As DTS.Column
    Set oTransformation = oCustomTask1.Transformations.New("DTSPump.DataPumpTransformCopy")
        oTransformation.Name = "DTSTransformation__38"
        oTransformation.TransformFlags = 63
        oTransformation.ForceSourceBlobsBuffered = 0
        oTransformation.ForceBlobsInMemory = False
        oTransformation.InMemoryBlobSize = 1048576
        oTransformation.TransformPhases = 4
        
        Set oColumn = oTransformation.SourceColumns.New("LMX_PTE_Type", 1)
            oColumn.Name = "LMX_PTE_Type"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 10
            oColumn.DataType = 130
            oColumn.Precision = 0
            oColumn.NumericScale = 0
            oColumn.Nullable = True
            
        oTransformation.SourceColumns.Add oColumn
        Set oColumn = Nothing

        Set oColumn = oTransformation.DestinationColumns.New("PTE_Type", 1)
            oColumn.Name = "PTE_Type"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 10
            oColumn.DataType = 130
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
Public Sub oCustomTask1_Trans_Sub39(ByVal oCustomTask1 As Object)

    Dim oTransformation As DTS.Transformation2
    Dim oTransProps As DTS.Properties
    Dim oColumn As DTS.Column
    Set oTransformation = oCustomTask1.Transformations.New("DTSPump.DataPumpTransformCopy")
        oTransformation.Name = "DTSTransformation__39"
        oTransformation.TransformFlags = 63
        oTransformation.ForceSourceBlobsBuffered = 0
        oTransformation.ForceBlobsInMemory = False
        oTransformation.InMemoryBlobSize = 1048576
        oTransformation.TransformPhases = 4
        
        Set oColumn = oTransformation.SourceColumns.New("85_Country", 1)
            oColumn.Name = "85_Country"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 15
            oColumn.DataType = 130
            oColumn.Precision = 0
            oColumn.NumericScale = 0
            oColumn.Nullable = True
            
        oTransformation.SourceColumns.Add oColumn
        Set oColumn = Nothing

        Set oColumn = oTransformation.DestinationColumns.New("PTELICNBR", 1)
            oColumn.Name = "PTELICNBR"
            oColumn.Ordinal = 1
            oColumn.Flags = 104
            oColumn.Size = 15
            oColumn.DataType = 130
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
