Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection

Public Class cusBehaviorBillDefault

    Friend WithEvents oMainForm As PPSDotNet.Form1
    Private oBillDefaults As cntBillDefault

    'Data Adapters
    Friend da_BillData As New OdbcDataAdapter
    Friend da_oEZPay As New OdbcDataAdapter

    'Data Sets
    Friend ds_BillData As New DataSet
    Friend ds_oEZPay As New DataSet

    'Connections
    Private BillData_Connection As New OdbcConnection(strconn)
    Private oEZPay_Connection As New OdbcConnection(strconn)

    'ODBC Commands
    Private BillData_Cmd As OdbcCommand
    Private oEZPay_Cmd As OdbcCommand

    'ODBC Transactions
    Private BillData_Trans As OdbcTransaction
    Private oEZPay_Trans As OdbcTransaction

    'Transaction Flags
    Friend BillData_TransCommitted As Boolean
    Friend oEZPay_TransCommitted As Boolean

    Private strSQL As String
    Private strBillingServer, strEZClaimPath, strEZClaimFile As String
    Private GotArrays As Boolean = False

    '*===============================
    '*	b i l l f o r m . h
    '*--------------------------------------------------------------
    '*	"#DEFINES" to give array column names so an array may
    '*	be addressed with by symbolic name rather than a number.
    '*===============================

    '#IFNDEF CRLF
    Friend CRLF As String = Chr(13) + Chr(10)
    '#ENDIF

    '#IFNDEF billform_h
    Friend billform_h

    '*--------------------------------------------------------------
    '*	Generic Arrays
    '*--------------------------------------------------------------

    '*--< Physician Library Table Array
    Friend kPFAID As Integer = 1  ' ID -> Primary Key
    Friend kPFAName As Integer = 2  ' Physician or Facility Name
    Friend kPFAEntType As Integer = 3  ' Entity Type
    Friend kPFALName As Integer = 4  ' Physician Last Name
    Friend kPFAFName As Integer = 5  ' Physician First Name
    Friend kPFAMName As Integer = 6  ' Physician Middle Name
    Friend kPFASfx As Integer = 7  ' Physician Suffix (MD, DDS,...)
    Friend kPFAPCdTyp As Integer = 8  ' Physician Primary Code Type
    Friend kPFAPIDCd As Integer = 9  ' Physician Primary ID Code
    Friend kPFAAddr1 As Integer = 10  ' Physician or Facility Address 1
    Friend kPFAAddr2 As Integer = 11  ' Physician or Facility Address 2
    Friend kPFACity As Integer = 12  ' Physician or Facility City
    Friend kPFAState As Integer = 13  ' Physician or Facility State
    Friend kPFAZip As Integer = 14  ' Physician or Facility Zip
    Friend kPFACntry As Integer = 15  ' Physician or Facility Country
    Friend kPFACdTyp1 As Integer = 16  ' Physician or Facility Code Type 1
    Friend kPFAIDCd1 As Integer = 17  ' Physician or Facility ID Code 1
    Friend kPFACdTyp2 As Integer = 18  ' Physician or Facility Code Type 2
    Friend kPFAIDCd2 As Integer = 19  ' Physician or Facility ID Code 2
    Friend kPFACdTyp3 As Integer = 20  ' Physician or Facility Code Type 3
    Friend kPFAIDCd3 As Integer = 21  ' Physician or Facility ID Code 3
    Friend kPFACdTyp4 As Integer = 22  ' Physician or Facility Code Type 4
    Friend kPFAIDCd4 As Integer = 23  ' Physician or Facility ID Code 4
    Friend kPFACdTyp5 As Integer = 24  ' Physician or Facility Code Type 5
    Friend kPFAIDCd5 As Integer = 25  ' Physician or Facility ID Code 5
    Friend kPFASpecCd As Integer = 26  ' Physician or Facility Specialty Code
    Friend kPFAPhone As Integer = 27  ' Physician or Facility Phone
    Friend kPFAFax As Integer = 28  ' Physician or Facility Fax
    Friend kPFAEMail As Integer = 29  ' Physician or Facility e-Mail
    Friend kPFAType As Integer = 30  ' Physician or Facility Type
    Friend kPFANotes As Integer = 31  ' Physician or Facility Notes
    Friend kPFACols As Integer = 31

    '*--< Provider type codes
    Friend kPTUnknown As Integer = 0
    Friend kPTAttending As Integer = 1
    Friend kPTBilling As Integer = 2
    Friend kPTFacility As Integer = 3
    Friend kPTGeneral As Integer = 4
    Friend kPTOrdering As Integer = 5
    Friend kPTReferring As Integer = 6
    Friend kPTRendering As Integer = 7
    Friend kPTSupervising As Integer = 8

    '*--< Group Table Array (EZClaim Contract Table)
    Friend kGTKey As Integer = 1  ' ID -> Primary Key
    Friend kGTGrpName As Integer = 2  ' Company/Group name
    Friend kGTProvID As Integer = 3  ' Provider ID if found
    Friend kGTCols As Integer = 3

    '*--< Payer Table Array
    Friend kYAKey As Integer = 1  ' ID -> Primary Key
    Friend kYAPayerID As Integer = 2 ' Payer's ID #
    Friend kYAIDExt As Integer = 3  ' Payer's ID # Extension
    Friend kYARecCd As Integer = 4  ' Payer's Code
    Friend kYAName As Integer = 5  ' Payer's Name
    Friend kYAAddr1 As Integer = 6  ' Payer's Address first line
    Friend kYAAddr2 As Integer = 7  ' Payer's Address second line
    Friend kYACity As Integer = 8  ' Payer's City
    Friend kYAState As Integer = 9  ' Payer's State or Province
    Friend kYAZip As Integer = 10  ' Payer's Postal Code
    Friend kYAPtnr As Integer = 11  ' Payer's 
    Friend kYAPhone As Integer = 12  ' Payer's Phone Number
    Friend kYAOfcNo As Integer = 13  ' Payer's Office Number
    Friend kYACols As Integer = 13

    '*--< Procedure Table Array
    Friend kPAProcID As Integer = 1  ' ID -> Primary Key
    Friend kPAPCode As Integer = 2
    Friend kPACharge As Integer = 3
    Friend kPAAdj As Integer = 4
    Friend kPAAllow As Integer = 5
    Friend kPADesc As Integer = 6
    Friend kPACat As Integer = 7
    Friend kPASCat As Integer = 8
    Friend kPAProdCd As Integer = 9
    Friend kPAGrpCd As Integer = 10
    Friend kPALibNm As Integer = 11
    Friend kPACols As Integer = 11

    '*--< Bill Item Table Array
    Friend kBIAFDate As Integer = 1
    Friend kBIATDate As Integer = 2
    Friend kBIACPT As Integer = 3
    Friend kBIAMod As Integer = 4
    Friend kBIADiag As Integer = 5
    Friend kBIADays As Integer = 6
    Friend kBIAUnits As Integer = 6
    Friend kBIACharge As Integer = 7
    Friend kBIAMonth As Integer = 8
    Friend kBIAWeek As Integer = 9
    Friend kBIAClaim As Integer = 10
    Friend kBIAProdCd As Integer = 11
    Friend kBIACols As Integer = 11

    '*--< Claim Form Table Array
    Friend kMAClaimNo As Integer = 1
    Friend kMARProv As Integer = 2
    Friend kMAFProv As Integer = 3
    Friend kMABProv As Integer = 4
    Friend kMADiag1 As Integer = 5
    Friend kMADiag2 As Integer = 6
    Friend kMADiag3 As Integer = 7
    Friend kMADiag4 As Integer = 8
    Friend kMATotal As Integer = 9
    Friend kMADue As Integer = 10
    Friend kMAAuth As Integer = 11
    Friend kMAFCDate As Integer = 12  ' In a date format for comparisons.
    Friend kMAGrpCd As Integer = 13  ' Group Code - Contract ID
    Friend kMACols As Integer = 13

    '*--------------------------------------------------------------
    '*	ICF/MR Billing Arrays
    '*--------------------------------------------------------------

    '*--< Census Array
    Friend kCADate As Integer = 1
    Friend kCAMonth As Integer = 2
    Friend kCAWeek As Integer = 3
    Friend kCAHasBed As Integer = 4
    Friend kCALivUnit As Integer = 5
    Friend kCAXtrn As Integer = 6
    Friend kCABill As Integer = 7
    Friend kCAPresent As Integer = 8
    Friend kCAAbsent As Integer = 9
    Friend kCACols As Integer = 9

    Friend kICFMR As Integer = 54 ' Default POS for ICF/MR

    '*--------------------------------------------------------------
    '*	Waiver (Session/Timeslips) Billing Arrays
    '*--------------------------------------------------------------

    '*--< Session Array
    Friend kSADate As Integer = 1
    Friend kSAMonth As Integer = 2
    Friend kSAWeek As Integer = 3
    Friend kSAPayer As Integer = 4
    Friend kSAPCode As Integer = 5
    Friend kSAPMod As Integer = 6
    Friend kSAPKey As Integer = 7
    Friend kSAUCost As Integer = 8
    Friend kSAUnits As Integer = 9
    Friend kSATotal As Integer = 10
    Friend kSATSlips As Integer = 11
    Friend kSAProdCd As Integer = 12
    Friend kSAGrpCd As Integer = 13
    Friend kSALibNm As Integer = 14
    Friend kSACols As Integer = 14


    Friend kWaiver As Integer = 99 ' Default POS for Waiver

    '*===============================
    '*	E n d   o f   B i l l F o r m . h
    '*===============================
    '#ENDIF

    Friend xPayer, xProc, xPhyFac As Integer
    Friend Structure struPayer
        Friend kYAKey As Integer ' oEZPay.fields("PayerKey").value        ' Record ID, PKey
        Friend kYAPayerID As String ' oEZPay.fields("PayerID").value
        Friend kYAIDExt As String ' oEZPay.fields("PayerIDExt").value
        Friend kYARecCd As String ' oEZPay.fields("PayerRecCode").value
        Friend kYAName As String ' oEZPay.fields("PayerName").value
        Friend kYAAddr1 As String ' oEZPay.fields("PayerAddr1").value
        Friend kYAAddr2 As String ' oEZPay.fields("PayerAddr2").value
        Friend kYACity As String ' oEZPay.fields("PayerCity").value
        Friend kYAState As String ' oEZPay.fields("PayerState").value
        Friend kYAZip As String ' oEZPay.fields("PayerZip").value
        Friend kYAPtnr As String ' oEZPay.fields("PartnershipInd").value
        Friend kYAPhone As String ' oEZPay.fields("PayerPhoneNumber").value
        Friend kYAOfcNo As String ' oEZPay.fields("OfficeNumber").value
    End Structure
    Friend aryPayer() As struPayer

    Friend Structure struPickPayer
        Friend kYAName As String
        Friend kYAKey As Integer
    End Structure
    Friend aryPickPayer() As struPickPayer

    Friend Structure struProcedure
        Friend kPAProcID As String ' oEZProc.fields("ProcID").value
        Friend kPAPCode As String ' oEZProc.fields("ProcCode").value
        Friend kPACharge As String ' oEZProc.fields("ProcCharge").value
        Friend kPAAdj As String ' oEZProc.fields("ProcAdjust").value
        Friend kPAAllow As String ' oEZProc.fields("ProcAllowed").value
        Friend kPADesc As String ' oEZProc.fields("ProcDescription").value
    End Structure
    Friend aryProcedure(0) As struProcedure

    Friend Structure struPickProcedure
        Friend kPAPCode As String
        Friend kPAProcID As Integer
    End Structure
    Friend aryPickProcedure() As struPickProcedure

    Friend Structure struPhyFac
        Friend kPFAID As String ' oEZPhyFac.fields("PhyRecID").value
        Friend kPFAName As String ' iif( isnull(oEZPhyFac.fields("PhyName").value), "", oEZPhyFac.fields("PhyName").value)
        Friend kPFAEntType As String ' iif( isnull(oEZPhyFac.fields("PhyEntityType").value), "", oEZPhyFac.fields("PhyEntityType").value)
        Friend kPFALName As String ' iif( isnull(oEZPhyFac.fields("PhyLastName").value), "", oEZPhyFac.fields("PhyLastName").value)
        Friend kPFAFName As String ' iif( isnull(oEZPhyFac.fields("PhyFirstName").value), "", oEZPhyFac.fields("PhyFirstName").value)
        Friend kPFAMName As String ' iif( isnull(oEZPhyFac.fields("PhyMiddleName").value), "", oEZPhyFac.fields("PhyMiddleName").value)
        Friend kPFASfx As String ' iif( isnull(oEZPhyFac.fields("PhySuffix").value), "", oEZPhyFac.fields("PhySuffix").value)
        Friend kPFAPCdTyp As String ' iif( isnull(oEZPhyFac.fields("PhyPrimaryCodeType").value), "", oEZPhyFac.fields("PhyPrimaryCodeType").value )
        Friend kPFAPIDCd As String ' iif( isnull(oEZPhyFac.fields("PhyPrimaryIDCode").value), "", oEZPhyFac.fields("PhyPrimaryIDCode").value )
        Friend kPFAAddr1 As String ' iif( isnull(oEZPhyFac.fields("PhyAddress1").value), "", oEZPhyFac.fields("PhyAddress1").value )
        Friend kPFAAddr2 As String ' iif( isnull(oEZPhyFac.fields("PhyAddress2").value), "", oEZPhyFac.fields("PhyAddress2").value )
        Friend kPFACity As String ' iif( isnull(oEZPhyFac.fields("PhyCity").value), "", oEZPhyFac.fields("PhyCity").value )
        Friend kPFAState As String ' iif( isnull(oEZPhyFac.fields("PhyState").value), "", oEZPhyFac.fields("PhyState").value )
        Friend kPFAZip As String ' iif( isnull(oEZPhyFac.fields("PhyZip").value), "", oEZPhyFac.fields("PhyZip").value )
        Friend kPFACntry As String ' iif( isnull(oEZPhyFac.fields("PhyCountryCode").value), "", oEZPhyFac.fields("PhyCountryCode").value )
        Friend kPFACdTyp1 As String ' iif( isnull(oEZPhyFac.fields("PhySecondaryCodeType1").value), "", oEZPhyFac.fields("PhySecondaryCodeType1").value )
        Friend kPFAIDCd1 As String ' iif( isnull(oEZPhyFac.fields("PhySecondaryIDCode1").value), "", oEZPhyFac.fields("PhySecondaryIDCode1").value )
        Friend kPFACdTyp2 As String ' iif( isnull(oEZPhyFac.fields("PhySecondaryCodeType2").value), "", oEZPhyFac.fields("PhySecondaryCodeType2").value )
        Friend kPFAIDCd2 As String ' iif( isnull(oEZPhyFac.fields("PhySecondaryIDCode2").value), "", oEZPhyFac.fields("PhySecondaryIDCode2").value )
        Friend kPFACdTyp3 As String ' iif( isnull(oEZPhyFac.fields("PhySecondaryCodeType3").value), "", oEZPhyFac.fields("PhySecondaryCodeType3").value )
        Friend kPFAIDCd3 As String ' iif( isnull(oEZPhyFac.fields("PhySecondaryIDCode3").value), "", oEZPhyFac.fields("PhySecondaryIDCode3").value )
        Friend kPFACdTyp4 As String ' iif( isnull(oEZPhyFac.fields("PhySecondaryCodeType4").value), "", oEZPhyFac.fields("PhySecondaryCodeType4").value )
        Friend kPFAIDCd4 As String ' iif( isnull(oEZPhyFac.fields("PhySecondaryIDCode4").value), "", oEZPhyFac.fields("PhySecondaryIDCode4").value )
        Friend kPFACdTyp5 As String ' iif( isnull(oEZPhyFac.fields("PhySecondaryCodeType5").value), "", oEZPhyFac.fields("PhySecondaryCodeType5").value )
        Friend kPFAIDCd5 As String ' iif( isnull(oEZPhyFac.fields("PhySecondaryIDCode5").value), "", oEZPhyFac.fields("PhySecondaryIDCode5").value )
        Friend kPFASpecCd As String ' iif( isnull(oEZPhyFac.fields("PhySpecialtyCode").value), "", oEZPhyFac.fields("PhySecondaryIDCode5").value )
        Friend kPFAPhone As String ' iif( isnull(oEZPhyFac.fields("PhyTelephone").value), "", oEZPhyFac.fields("PhyTelephone").value )
        Friend kPFAFax As String ' iif( isnull(oEZPhyFac.fields("PhyFax").value), "", oEZPhyFac.fields("PhyFax").value )
        Friend kPFAEMail As String ' iif( isnull(oEZPhyFac.fields("PhyEMail").value), "", oEZPhyFac.fields("PhyEMail").value )
        Friend kPFAType As String ' iif( isnull(oEZPhyFac.fields("PhyType").value), "", oEZPhyFac.fields("PhyType").value )
        Friend kPFANotes As String ' iif( isnull(oEZPhyFac.fields("PhyNotes").value), "", oEZPhyFac.fields("PhyNotes").value )
    End Structure
    Friend aryPhyFac() As struPhyFac

    Friend Structure struPickPhyFac
        Friend NameID As String
        Friend ID As Integer
        Friend Name As String
        Friend IDCd As String
    End Structure
    Friend aryPickRendProv(0) As struPickPhyFac
    Friend aryPickFacProv(0) As struPickPhyFac
    Friend aryPickBillProv(0) As struPickPhyFac
    Friend aryPickPhyFac(0) As struPickPhyFac

    Private lFirstTime As Boolean = True

    Friend Sub ActionOnBillDefault_Load(ByRef oCtrl As cntBillDefault, ByRef oForm As PPSDotNet.Form1)

        oBillDefaults = oCtrl
        oMainForm = oForm

        ' Bind the various container controls 
        ' to procedures of this class
        '------------------------------------
        PerformLogicBindings()

        If lFirstTime Then
            lFirstTime = False

            FormatContainer()
            Load_BillData_Data()
        Else
            StartBillDataTransaction()
        End If



    End Sub 'ActionOnBillDefault_Load
    Private Sub StartBillDataTransaction()
        Get_BillData_Connection()
        BillData_Trans = BillData_Connection.BeginTransaction(IsolationLevel.ReadUncommitted)
        BillData_Cmd.Transaction = BillData_Trans
        BillData_TransCommitted = False
    End Sub

    Private Sub FormatContainer()

        With oBillDefaults
            .Visible = False
            BillData_TransCommitted = True
            .btnSpellChkr.Enabled = False
            '*===================================
            '*	GForm1.Load()
            '*-----------------------------------------------------------------
            '*	1.	Setup PUBLIC form object pointer
            '*	2.	Use PPS.PRG as master source of Server Name and DataBase Name
            '*	3.	Connect to SQL Server.
            '*	4.	Load EZClaim Payer Table data
            '*	5.	Load EZClaim Procedure Table data
            '*	6.	Load EZClaim Physician Library Table data
            '*	7.	Release Connection for now.
            '*	8.	Construct the SQL statement.
            '*	9.	Setup and call gform's dataload.
            '*===================================
            strSQL = ""

            '*	1.	Setup public form object pointer
            'BillDefForm = me    ' Replaced with oBillDefaults

            '*	2.	Use PPS.PRG as master source of Server Name and DataBase Name
            strBillingServer = strEZClaimServer
            strEZClaimPath = Path.GetDirectoryName(Trim(strEZClaimDataBase))
            strEZClaimFile = Path.GetFileName(strEZClaimDataBase.Trim)

            '*	3.	Connect to SQL Server.
            If BillData_TransCommitted Then
                StartBillDataTransaction()
            End If

            GotArrays = True
            '*	4.	Load EZClaim Payer Table data
            If (Not mBuildPayerArray()) Then
                GotArrays = False
            End If

            '*	5.	Load EZClaim Procedure Table data
            If (Not mBuildProcArray()) Then
                GotArrays = False
            End If

            '*	6.	Load EZClaim Physician Library Table data
            If (Not mBuildPhyFacArray()) Then
                GotArrays = False
            End If

            '*	7.	Release Connection for now.
            'do dropconn
            If GotArrays Then
                '*	8.	Construct the SQL statement.
                strSQL = "SELECT "
                strSQL = strSQL + "b.IPPayerKey, b.IPPayerName, b.IPPayerID, "
                strSQL = strSQL + "b.ISPayerKey, b.ISPayerName, b.ISPayerID, "
                strSQL = strSQL + "b.IRProvKey,  b.IRProvName,  b.IRProvID, "
                strSQL = strSQL + "b.IFProvKey,  b.IFProvName,  b.IFProvID, "
                strSQL = strSQL + "b.IBProvKey,  b.IBProvName,  b.IBProvID, "

                strSQL = strSQL + "b.WPPayerKey, b.WPPayerName, b.WPPayerID, "
                strSQL = strSQL + "b.WSPayerKey, b.WSPayerName, b.WSPayerID, "
                strSQL = strSQL + "b.WRProvKey,  b.WRProvName,  b.WRProvID, "
                strSQL = strSQL + "b.WFProvKey,  b.WFProvName,  b.WFProvID, "
                strSQL = strSQL + "b.WBProvKey,  b.WBProvName,  b.WBProvID, "

                strSQL = strSQL + "b.IBillMonthly, b.IBillWeekly, "
                strSQL = strSQL + "b.WBillMonthly, b.WBillWeekly, "
                strSQL = strSQL + "b.ICFMR, 	   b.Waiver, "
                strSQL = strSQL + "b.BillData_Key "

                strSQL = strSQL + "FROM BillData AS b "
                strSQL = strSQL + "WHERE b.Client_Key = 0 "             ' Default data record for agency.
                strSQL = strSQL + "ORDER BY b.DefaultType "             ' Sort by type of system default.

                '*	9.	Setup and call gform's dataload.
                'With BillDefForm
                '    .query = strSQL
                '    .poststartcol = 1
                '    .postcols = 37
                '    DoDefault()
                '    endwith()

            Else
                '.Close()
            End If
        End With 'oBillDefaults

    End Sub

    Private Sub Load_BillData_Data()
        If BillData_TransCommitted Then
            StartBillDataTransaction
        End If

        ' 0. b.IPPayerKey, 
        ' 1. b.IPPayerName, 
        ' 2. b.IPPayerID, 
        ' 3. b.ISPayerKey, 
        ' 4. b.ISPayerName, 
        ' 5. b.ISPayerID, 
        ' 6. b.IRProvKey,  
        ' 7. b.IRProvName, 
        ' 8. b.IRProvID, 
        ' 9. b.IFProvKey,  
        '10. b.IFProvName, 
        '11. b.IFProvID, 
        '12. b.IBProvKey,  
        '13. b.IBProvName, 
        '14. b.IBProvID,
        '15. b.WPPayerKey, 
        '16. b.WPPayerName, 
        '17. b.WPPayerID,
        '18. b.WSPayerKey, 
        '19. b.WSPayerName, 
        '20. b.WSPayerID,
        '21. b.WRProvKey,  
        '22. b.WRProvName, 
        '23. b.WRProvID,
        '24. b.WFProvKey,  
        '25. b.WFProvName, 
        '26. b.WFProvID,
        '27. b.WBProvKey,  
        '28. b.WBProvName, 
        '29. b.WBProvID,
        '30. b.IBillMonthly, 
        '31. b.IBillWeekly, 
        '32. b.WBillMonthly, 
        '33. b.WBillWeekly, 
        '34. b.ICFMR, 	   
        '35. b.Waiver,
        '36. b.BillData_Key

        Try
            BillData_Cmd.CommandText = strSQL
            da_BillData.SelectCommand = BillData_Cmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(da_BillData)
            da_BillData.Fill(ds_BillData, "BillData")
            Try
                da_BillData.InsertCommand = cb.GetInsertCommand()
            Catch ex As Exception
                MsgBox("Unable to create Insert command for BillData", MsgBoxStyle.OkOnly)
            End Try
            Try
                da_BillData.UpdateCommand = cb.GetUpdateCommand()
            Catch ex As Exception
                MsgBox("Unable to create Update Command for BillData")
                'Dim tq As String
                'tq = "UPDATE ENROLL SET TITLE=?, PROVIDER=?, ENROLL_KEY=? "

                'da_BillData.UpdateCommand = New OdbcCommand(tq, BillData_Connection)
                ' 0. TITLE, 
                'da_BillData.UpdateCommand.Parameters.Add("@TITLE", OdbcType.Char)
                'da_BillData.UpdateCommand.Parameters(0).SourceColumn = "TITLE"
                ' 1. PROVIDER, 
                'da_BillData.UpdateCommand.Parameters.Add("@PROVIDER", OdbcType.Char)
                'da_BillData.UpdateCommand.Parameters(1).SourceColumn = "PROVIDER"
                ' 2. START, 
                'da_BillData.UpdateCommand.Parameters.Add("@START", OdbcType.DateTime)
                'da_BillData.UpdateCommand.Parameters(2).SourceColumn = "START"
                'da_BillData.UpdateCommand.Parameters.Add("@ENROLL_KEY", OdbcType.Int)
                'da_BillData.UpdateCommand.Parameters(16).SourceColumn = "ENROLL_KEY"
                'da_BillData.UpdateCommand.Transaction = da_BillData.InsertCommand.Transaction

            End Try
            Try
                da_BillData.DeleteCommand = cb.GetDeleteCommand()
            Catch ex As Exception
                MsgBox("Unable to create Delete Command for BillData")
                'da_BillData.DeleteCommand = New OdbcCommand("DELETE BillData WHERE BillData_KEY = ?", BillData_Connection)
                'da_BillData.DeleteCommand.Parameters.Add("@SERVOBJ_KEY", OdbcType.Int)
                'da_BillData.DeleteCommand.Parameters(0).Value = "SERVOBJ_KEY"
                'da_BillData.DeleteCommand.Transaction = da_BillData.InsertCommand.Transaction
            End Try
        Catch ex As Exception
            MsgBox("Error: Unable to access BillData - " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select BillData")
        End Try
    End Sub
    Private Function Get_BillData_Connection() As OdbcConnection
        Try
            BillData_Connection.Open()
            BillData_Cmd = BillData_Connection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection for BillData table" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return BillData_Connection
    End Function

    Private Function mBuildPayerArray() As Boolean
        '*====================================
        '* BillDefForm.mBuildPayerArray()
        '*------------------------------------------------------------------------
        '*	1.  Build SQL statement.
        '*	2.	Execute SQL statement.
        '*	3.  Test results for errors.
        '*	4.	If no Payer records, major problem.
        '*	5.	If good, loop through results to build array.
        '*	6.	Extract data from array.
        '*====================================
        '#include "billform.h"

        '*	1.  Build SQL statement.
        Dim strSQLGetPayer As String = "SELECT * "
        strSQLGetPayer = strSQLGetPayer + " FROM [" + strBillingServer.Trim + "]...[Payer Table] as y "
        '*strSQLGetPayer = strSQLGetPayer + " ORDER BY y.PayerName "

        '*	2.	Execute SQL statement.
        oEZPay_Connection.Open()
        Try
            oEZPay_Cmd.CommandText = strSQLGetPayer
            da_oEZPay.SelectCommand = oEZPay_Cmd
            da_oEZPay.Fill(ds_oEZPay, "oEZPay")
        Catch ex As Exception
            MsgBox("Unable to access EZClaim database " + ex.Message, MsgBoxStyle.Information + MsgBoxStyle.OkOnly)
        End Try
        'oEZPay = oConnection.Execute(strSQLGetPayer)

        '*	3.  Test results for errors.
        'for each error in oConnection.Errors
        '  if error.number<>0
        '    if error.number = -2147217843
        '      elog=elog+error.description+chr(13)+chr(10)
        '                Else
        '      elog=elog+error.description+' #'+ltrim(str(error.number,14))+chr(13)+chr(10)
        '                End If
        '                timedmessage("Getting EZ Payer Table: " + elog)
        '                Me.formCancel.Click()
        '            End If
        'next error

        '*	4.	If no Payer records, major problem.
        xPayer = 0
        If ds_oEZPay.Tables(0).Rows.Count = 0 Then 'IF ( oEZPay.bof() .and. oEZPay.eof() ) .or. ( oEZPay.RecordCount = 0 )
            Dim msg As String
            msg = "  There are no Payers defined in EZClaim. You will be unable to do "
            msg = msg + "billing until there are Payers in EZClaim. You may also need to "
            msg = msg + "execute PPS - 'Agency | Default Billing Setup' to assign default "
            msg = msg + "Payers for all " + mkplural(ReferToCli).ToLower + ". You may also need to "
            msg = msg + "setup additional non-default Payers for some of the "
            msg = msg + mkplural(ReferToCli).ToLower + "." + CRLF
            msg = msg + "  Also, if there are no Providers or Procedures defined in EZClaim, "
            msg = msg + "you will receive a message very similar to this one for the same reason."
            MsgBox(msg, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "EZ Claim Setup")
            Return False
            Exit Function
        End If

        '*	5.	If good, loop through results to build array.
        xPayer = 0
        'oEZPay.MoveFirst()
        Dim rowoEZPay As DataRow
        ReDim aryPayer(ds_oEZPay.Tables(0).Rows.Count - 1)
        For Each rowoEZPay In ds_oEZPay.Tables(0).Rows 'do while  not  oEZPay.eof() .and.  not  oEZPay.bof()
            aryPayer(xPayer).kYAKey = rowoEZPay("PayerKey")        ' Record ID, PKey
            aryPayer(xPayer).kYAPayerID = rowoEZPay("PayerID")
            aryPayer(xPayer).kYAIDExt = rowoEZPay("PayerIDExt")
            aryPayer(xPayer).kYARecCd = rowoEZPay("PayerRecCode")
            aryPayer(xPayer).kYAName = rowoEZPay("PayerName")
            aryPayer(xPayer).kYAAddr1 = rowoEZPay("PayerAddr1")
            aryPayer(xPayer).kYAAddr2 = rowoEZPay("PayerAddr2")
            aryPayer(xPayer).kYACity = rowoEZPay("PayerCity")
            aryPayer(xPayer).kYAState = rowoEZPay("PayerState")
            aryPayer(xPayer).kYAZip = rowoEZPay("PayerZip")
            aryPayer(xPayer).kYAPtnr = rowoEZPay("PartnershipInd")
            aryPayer(xPayer).kYAPhone = rowoEZPay("PayerPhoneNumber")
            aryPayer(xPayer).kYAOfcNo = rowoEZPay("OfficeNumber")
            xPayer = xPayer + 1
        Next

        '*	6.	Extract data from array.
        mExtractPayerData()

        Return True
    End Function
    Public Function mExtractPayerData() As Boolean
        '*====================================
        '* BillDefForm.mExtractPayerData()
        '*------------------------------------------------------------------------
        '*	1.	Dimension array to the number of payers we have.
        '*	2. 	Load pertinent data for array
        '*====================================
        '#include billform.h
        'local(i, strID)
        Dim i As Integer
        Dim strID As String
        '*	1.	Dimension array to the number of payers we have.
        ReDim aryPickPayer(aryPayer.GetUpperBound(0)) 'dimension aryPickPayer[alen(aryPayer,1),2]
        '*	2. 	Load pertinent data for array
        If xPayer = 0 Then
            aryPickPayer(0).kYAName = "<None available in EZClaim>"
            aryPickPayer(0).kYAKey = 0
        Else
            For i = 1 To aryPayer.GetUpperBound(0) 'alen(aryPayer, 1)
                strID = ""
                If aryPayer(i).kYAPayerID.Length > 0 Then 'len(aryPayer[i,kYAPayerID]) > 0
                    strID = " (" + aryPayer(i).kYAPayerID.Trim + ")"
                End If
                aryPickPayer(i).kYAName = aryPayer(i).kYAName.Trim + strID
                aryPickPayer(i).kYAKey = aryPayer(i).kYAKey
            Next
        End If

    End Function
    Public Function mBuildProcArray() As Boolean
        '*====================================
        '* BillForm.mBFBuildProcArray()
        '*------------------------------------------------------------------------
        '*	1.  Build SQL statement.
        '*	2.	Execute SQL statement.
        '*	3.  Test results for errors.
        '*	4.	If no Procedure records, major problem.
        '*	5.	If good, loop through results to build array.
        '*	6.	Extract data from array.
        '*	7.  If debugging, print out the array.
        '*====================================
        '#include "billform.h"

        '*	1.  Build SQL statement.
        Dim strSQLGetProc As String = "SELECT * "
        strSQLGetProc = strSQLGetProc + " FROM [" + strBillingServer.Trim + "]...[Procedure Code Library] as b "
        '*strSQLGetProc = strSQLGetProc + " ORDER BY b.ProcCode "

        '*	2.	Execute SQL statement.
        Try
            oEZPay_Cmd.CommandText = strSQLGetProc
            da_oEZPay.SelectCommand = oEZPay_Cmd
            da_oEZPay.Fill(ds_oEZPay, "EZProc")
        Catch ex As Exception
            MsgBox("Unable to access EZClaim database for Proc Codes " + ex.Message, MsgBoxStyle.Information + MsgBoxStyle.OkOnly)
        End Try
        'oEZProc = oConnection.Execute(strSQLGetProc)

        '*	3.  Test results for errors.
        'for each error in oConnection.Errors
        '  if error.number<>0
        '    if error.number = -2147217843
        '      elog=elog+error.description+chr(13)+chr(10)
        '                Else
        '      elog=elog+error.description+' #'+ltrim(str(error.number,14))+chr(13)+chr(10)
        '                End If
        '                timedmessage("Getting EZ Procedure Table: " + elog)
        '                formCancel.Click()
        '            End If
        'next error

        '*	4.	If no Procedure records, major problem.
        xProc = 0
        If ds_oEZPay.Tables("EZProc").Rows.Count = 0 Then '(oEZProc.eof().and.oEZProc.bof()).or.oEZProc.RecordCount = 0 Then
            Dim msg As String = "  There are no Procedures defined in EZClaim. You will be unable to do "
            msg = msg + "billing until there are Procedures in EZClaim. You may also need to "
            msg = msg + "execute PPS - 'Agency | Default Billing Setup' to assign default "
            msg = msg + "Procedures for all " + mkplural(ReferToCli).ToLower + ". You may also need to "
            msg = msg + "setup additional non-default Procedures for some "
            msg = msg + mkplural(ReferToCli).ToLower + "." + CRLF
            msg = msg + "  Also, if there are no Payers or Providers defined in EZClaim, "
            msg = msg + "you will receive a message very similar to this one for the same reason."
            MsgBox(msg, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "EZ Claim Setup")
            Return False
            Exit Function
        End If

        '*	5.	If good, loop through results to build array.
        xProc = 0
        'oEZProc.MoveFirst()
        ReDim aryProcedure(ds_oEZPay.Tables("EZProc").Rows.Count - 1)
        Dim rowProc As DataRow
        For Each rowProc In ds_oEZPay.Tables("EZProc").Rows 'do while .not. oEZProc.eof() .and. .not. oEZProc.bof()
            aryProcedure(xProc).kPAProcID = rowProc("ProcID")
            aryProcedure(xProc).kPAPCode = rowProc("ProcCode")
            aryProcedure(xProc).kPACharge = rowProc("ProcCharge")
            aryProcedure(xProc).kPAAdj = rowProc("ProcAdjust")
            aryProcedure(xProc).kPAAllow = rowProc("ProcAllowed")
            aryProcedure(xProc).kPADesc = rowProc("ProcDescription")
            xProc = xProc + 1
        Next

        '*	6.	Extract data from array.
        mExtractProcData()

        Return True

    End Function
    Public Function mExtractProcData() As Boolean
        '*====================================
        '* BillDefForm.mExtractProcData()
        '*------------------------------------------------------------------------
        '*	1.	Dimension array to the number of procs we have.
        '*	2. 	Load pertinent data for array
        '*====================================
        '#include billform.h
        'local(i, strID)
        Dim I As Integer
        Dim strID As String
        '*	1.	Dimension array to the number of payers we have.
        ReDim aryPickProcedure(aryProcedure.GetUpperBound(0)) '[alen(aryProcedure,1),2]
        '*	2. 	Load pertinent data for array
        If xProc = 0 Then
            aryPickProcedure(0).kPAPCode = "<None available in EZClaim>"
            aryPickProcedure(0).kPAProcID = 0
        Else
            For I = 0 To aryProcedure.GetUpperBound(0) 'alen(aryProcedure, 1)
                strID = ""
                If aryProcedure(I).kPAPCode.Length > 0 Then
                    strID = "@ $" + aryProcedure(I).kPACharge.ToString.Trim + "  (" + aryProcedure(I).kPADesc.Trim + ") "
                End If
                aryPickProcedure(I).kPAPCode = aryProcedure(I).kPAPCode.Trim + "  " + strID
                aryPickProcedure(I).kPAProcID = aryProcedure(I).kPAProcID
            Next
        End If

    End Function
    Public Function mBuildPhyFacArray() As Boolean
        '*====================================
        '* BillForm.mBuildPhyFacArray()
        '*------------------------------------------------------------------------
        '*	1.  Build SQL statement.
        '*	2.	Execute SQL statement.
        '*	3.  Test results for errors.
        '*	4.	If no Provider records, major problem.
        '*	5.	If good, loop through results to build array.
        '*	6.	Extract data from array.
        '*	7.  If debugging, print out the array.
        '*====================================
        '#include "billform.h"

        '*	1.  Build SQL statement.
        Dim strSQLGetPFac As String = "SELECT "
        strSQLGetPFac = strSQLGetPFac + "f.PhyRecID, "
        strSQLGetPFac = strSQLGetPFac + "f.PhyName, "
        strSQLGetPFac = strSQLGetPFac + "f.PhyEntityType, "
        strSQLGetPFac = strSQLGetPFac + "f.PhyLastName, "
        strSQLGetPFac = strSQLGetPFac + "f.PhyFirstName, "
        strSQLGetPFac = strSQLGetPFac + "f.PhyMiddleName, "
        strSQLGetPFac = strSQLGetPFac + "f.PhySuffix, "
        strSQLGetPFac = strSQLGetPFac + "f.PhyPrimaryCodeType, "
        strSQLGetPFac = strSQLGetPFac + "f.PhyPrimaryIDCode, "
        strSQLGetPFac = strSQLGetPFac + "f.PhyAddress1, "
        strSQLGetPFac = strSQLGetPFac + "f.PhyAddress2, "
        strSQLGetPFac = strSQLGetPFac + "f.PhyCity, "
        strSQLGetPFac = strSQLGetPFac + "f.PhyState, "
        strSQLGetPFac = strSQLGetPFac + "f.PhyZip, "
        strSQLGetPFac = strSQLGetPFac + "f.PhyCountryCode, "
        strSQLGetPFac = strSQLGetPFac + "f.PhySecondaryCodeType1, "
        strSQLGetPFac = strSQLGetPFac + "f.PhySecondaryIDCode1, "
        strSQLGetPFac = strSQLGetPFac + "f.PhySecondaryCodeType2, "
        strSQLGetPFac = strSQLGetPFac + "f.PhySecondaryIDCode2, "
        strSQLGetPFac = strSQLGetPFac + "f.PhySecondaryCodeType3, "
        strSQLGetPFac = strSQLGetPFac + "f.PhySecondaryIDCode3, "
        strSQLGetPFac = strSQLGetPFac + "f.PhySecondaryCodeType4, "
        strSQLGetPFac = strSQLGetPFac + "f.PhySecondaryIDCode4, "
        strSQLGetPFac = strSQLGetPFac + "f.PhySecondaryCodeType5, "
        strSQLGetPFac = strSQLGetPFac + "f.PhySecondaryIDCode5, "
        strSQLGetPFac = strSQLGetPFac + "f.PhySpecialtyCode, "
        strSQLGetPFac = strSQLGetPFac + "f.PhyTelephone, "
        strSQLGetPFac = strSQLGetPFac + "f.PhyFax, "
        strSQLGetPFac = strSQLGetPFac + "f.PhyEMail, "
        strSQLGetPFac = strSQLGetPFac + "f.PhyType, "
        strSQLGetPFac = strSQLGetPFac + "f.PhyNotes "
        strSQLGetPFac = strSQLGetPFac + " FROM [" + strBillingServer.Trim + "]...[Physician Library Table] as f "
        '*strSQLGetPFac = strSQLGetPFac + " ORDER BY f.PhyRecID "

        '*	2.	Execute SQL statement.
        'oEZPhyFac = oConnection.Execute(strSQLGetPFac)
        Try
            oEZPay_Cmd.CommandText = strSQLGetPFac
            da_oEZPay.SelectCommand = oEZPay_Cmd
            da_oEZPay.Fill(ds_oEZPay, "EZPFac")
        Catch ex As Exception
            MsgBox("Unable to access EZClaim database for PhyFac " + ex.Message, MsgBoxStyle.Information + MsgBoxStyle.OkOnly)
        End Try

        '*	3.  Test results for errors.
        'for each error in oConnection.Errors
        '  if error.number<>0
        '    if error.number = -2147217843
        '      elog=elog+error.description+chr(13)+chr(10)
        '                Else
        '      elog=elog+error.description+' #'+ltrim(str(error.number,14))+chr(13)+chr(10)
        '                End If
        '                timedmessage("Getting EZ Procedure Table: " + elog)
        '                formCancel.click()
        '            End If
        'next error

        '*	4.	If no Provider records, major problem.
        xPhyFac = 0
        If ds_oEZPay.Tables("EZPFac").Rows.Count = 0 Then '( oEZPhyFac.bof() .and. oEZPhyFac.eof() ) .or. ( oEZPhyFac.RecordCount = 0 )
            Dim msg As String = "  There are no Providers (Physicians/Facilities) defined in EZClaim."
            msg = msg + "You will be unable to do billing until there are Providers in EZClaim."
            msg = msg + "You may also need to execute PPS - 'Agency | Default Billing Setup' "
            msg = msg + "to assign default Providers for all " + mkplural(ReferToCli).Trim + ". You "
            msg = msg + "may also need to setup additional non-default Providers for some of the " + mkplural(ReferToCli).Trim + "." + CRLF
            msg = msg + "  Also, if there are no Payers or Procedures defined in EZClaim, "
            msg = msg + "you will receive a message very similar to this one for the same reason."
            MsgBox(msg, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "EZ Claim Setup")
            Return False
            Exit Function
        End If

        '*	5.	If good, loop through results to build array.
        xPhyFac = 0
        'oEZPhyFac.MoveFirst()
        ReDim aryPhyFac(ds_oEZPay.Tables("EZPFac").Rows.Count - 1)
        Dim rowPhyFac As DataRow
        For Each rowPhyFac In ds_oEZPay.Tables("EZPFac").Rows 'do while .not. oEZPhyFac.eof() .and. .not. oEZPhyFac.bof()
            aryPhyFac(xPhyFac).kPFAID = rowPhyFac("PhyRecID").value
            aryPhyFac(xPhyFac).kPFAName = IIf(rowPhyFac("PhyName").Equals(System.DBNull.Value), "", rowPhyFac("PhyName"))
            aryPhyFac(xPhyFac).kPFAEntType = IIf(rowPhyFac("PhyEntityType").Equals(System.DBNull.Value), "", rowPhyFac("PhyEntityType"))
            aryPhyFac(xPhyFac).kPFALName = IIf(rowPhyFac("PhyLastName").Equals(System.DBNull.Value), "", rowPhyFac("PhyLastName"))
            aryPhyFac(xPhyFac).kPFAFName = IIf(rowPhyFac("PhyFirstName").Equals(System.DBNull.Value), "", rowPhyFac("PhyFirstName"))
            aryPhyFac(xPhyFac).kPFAMName = IIf(rowPhyFac("PhyMiddleName").Equals(System.DBNull.Value), "", rowPhyFac("PhyMiddleName"))
            aryPhyFac(xPhyFac).kPFASfx = IIf(rowPhyFac("PhySuffix").Equals(System.DBNull.Value), "", rowPhyFac("PhySuffix"))
            aryPhyFac(xPhyFac).kPFAPCdTyp = IIf(rowPhyFac("PhyPrimaryCodvalue").Equals(System.DBNull.Value), "", rowPhyFac("PhyPrimaryCodeType").value)
            aryPhyFac(xPhyFac).kPFAPIDCd = IIf(rowPhyFac("PhyPrimaryIDvalue").Equals(System.DBNull.Value), "", rowPhyFac("PhyPrimaryIDCode").value)
            aryPhyFac(xPhyFac).kPFAAddr1 = IIf(rowPhyFac("PhyAddrvalue").Equals(System.DBNull.Value), "", rowPhyFac("PhyAddress1").value)
            aryPhyFac(xPhyFac).kPFAAddr2 = IIf(rowPhyFac("PhyAddrvalue").Equals(System.DBNull.Value), "", rowPhyFac("PhyAddress2").value)
            aryPhyFac(xPhyFac).kPFACity = IIf(rowPhyFac("PhyCvalue").Equals(System.DBNull.Value), "", rowPhyFac("PhyCity").value)
            aryPhyFac(xPhyFac).kPFAState = IIf(rowPhyFac("PhySvalue").Equals(System.DBNull.Value), "", rowPhyFac("PhyState").value)
            aryPhyFac(xPhyFac).kPFAZip = IIf(rowPhyFac("PhyZvalue").Equals(System.DBNull.Value), "", rowPhyFac("PhyZip").value)
            aryPhyFac(xPhyFac).kPFACntry = IIf(rowPhyFac("PhyCountryvalue").Equals(System.DBNull.Value), "", rowPhyFac("PhyCountryCode").value)
            aryPhyFac(xPhyFac).kPFACdTyp1 = IIf(rowPhyFac("PhySecondaryCodevalue").Equals(System.DBNull.Value), "", rowPhyFac("PhySecondaryCodeType1").value)
            aryPhyFac(xPhyFac).kPFAIDCd1 = IIf(rowPhyFac("PhySecondaryIDCvalue").Equals(System.DBNull.Value), "", rowPhyFac("PhySecondaryIDCode1").value)
            aryPhyFac(xPhyFac).kPFACdTyp2 = IIf(rowPhyFac("PhySecondaryCodevalue").Equals(System.DBNull.Value), "", rowPhyFac("PhySecondaryCodeType2").value)
            aryPhyFac(xPhyFac).kPFAIDCd2 = IIf(rowPhyFac("PhySecondaryIDCvalue").Equals(System.DBNull.Value), "", rowPhyFac("PhySecondaryIDCode2").value)
            aryPhyFac(xPhyFac).kPFACdTyp3 = IIf(rowPhyFac("PhySecondaryCodevalue").Equals(System.DBNull.Value), "", rowPhyFac("PhySecondaryCodeType3").value)
            aryPhyFac(xPhyFac).kPFAIDCd3 = IIf(rowPhyFac("PhySecondaryIDCvalue").Equals(System.DBNull.Value), "", rowPhyFac("PhySecondaryIDCode3").value)
            aryPhyFac(xPhyFac).kPFACdTyp4 = IIf(rowPhyFac("PhySecondaryCodevalue").Equals(System.DBNull.Value), "", rowPhyFac("PhySecondaryCodeType4").value)
            aryPhyFac(xPhyFac).kPFAIDCd4 = IIf(rowPhyFac("PhySecondaryIDCvalue").Equals(System.DBNull.Value), "", rowPhyFac("PhySecondaryIDCode4").value)
            aryPhyFac(xPhyFac).kPFACdTyp5 = IIf(rowPhyFac("PhySecondaryCodevalue").Equals(System.DBNull.Value), "", rowPhyFac("PhySecondaryCodeType5").value)
            aryPhyFac(xPhyFac).kPFAIDCd5 = IIf(rowPhyFac("PhySecondaryIDCvalue").Equals(System.DBNull.Value), "", rowPhyFac("PhySecondaryIDCode5").value)
            aryPhyFac(xPhyFac).kPFASpecCd = IIf(rowPhyFac("PhySpecialtvalue").Equals(System.DBNull.Value), "", rowPhyFac("PhySecondaryIDCode5").value)
            aryPhyFac(xPhyFac).kPFAPhone = IIf(rowPhyFac("PhyTelepvalue").Equals(System.DBNull.Value), "", rowPhyFac("PhyTelephone").value)
            aryPhyFac(xPhyFac).kPFAFax = IIf(rowPhyFac("PhyFvalue").Equals(System.DBNull.Value), "", rowPhyFac("PhyFax").value)
            aryPhyFac(xPhyFac).kPFAEMail = IIf(rowPhyFac("PhyEvalue").Equals(System.DBNull.Value), "", rowPhyFac("PhyEMail").value)
            aryPhyFac(xPhyFac).kPFAType = IIf(rowPhyFac("PhyTvalue").Equals(System.DBNull.Value), "", rowPhyFac("PhyType").value)
            aryPhyFac(xPhyFac).kPFANotes = IIf(rowPhyFac("PhyNotes").Equals(System.DBNull.Value), "", rowPhyFac("PhyNotes").value)
            xPhyFac = xPhyFac + 1
        Next

        '*	6.	Sort the array
        'asort(aryPhyFac, 2, -1, 0, 1)
        aryPhyFac.Sort(aryPhyFac)

        '*	7.	Extract data from array.
        mExtractPhyFacData()
        Return True

    End Function
    Public Function mExtractPhyFacData() As Boolean
        '*====================================
        '* BillDefForm.mExtractPhyFacData()
        '*------------------------------------------------------------------------
        '*	1.	Dimension array to the number of payers we have.
        '*	2. 	Load pertinent data for array
        '*====================================
        '#include billform.h
        'local(i, j, k, m, n, strID)
        Dim i, j, k, m, n As Integer
        Dim strID As String

        '*	1.	Dimension array to the number of providers we have.
        ReDim aryPickPhyFac(aryPhyFac.GetUpperBound(0))
        '*	[1] Name or description
        '*	[2] Key
        '*	[3] KeyData1 (Name)
        '*	[4] KeyData2 (ID#)

        j = 0
        ReDim aryPickRendProv(0)
        aryPickRendProv(0).NameID = ""
        aryPickRendProv(0).ID = 0
        aryPickRendProv(0).Name = ""
        aryPickRendProv(0).IDCd = ""
        k = 0
        ReDim aryPickFacProv(0)
        aryPickFacProv(0).NameID = ""
        aryPickFacProv(0).ID = 0
        aryPickFacProv(0).Name = ""
        aryPickFacProv(0).IDCd = ""
        m = 0
        ReDim aryPickBillProv(0)
        aryPickBillProv(0).NameID = ""
        aryPickBillProv(0).ID = 0
        aryPickBillProv(0).Name = ""
        aryPickBillProv(0).IDCd = ""

        '*	2. 	Load pertinent data for array
        For i = 0 To aryPhyFac.GetUpperBound(0) 'alen(aryPhyFac, 1)
            strID = ""
            If aryPhyFac(i).kPFAPIDCd.Length > 0 Then
                strID = " (" + aryPhyFac(i).kPFAPIDCd.Trim + ")"
            End If

            aryPickPhyFac(i).NameID = aryPhyFac(i).kPFAName.Trim + strID
            aryPickPhyFac(i).ID = aryPhyFac(i).kPFAID
            aryPickPhyFac(i).Name = aryPhyFac(i).kPFAName
            aryPickPhyFac(i).IDCd = aryPhyFac(i).kPFAPIDCd

            If aryPhyFac(i).kPFAType.Trim.ToUpper = "GENERAL" Or aryPhyFac(i).kPFAType.Trim.ToUpper = "RENDERING" Then
                If j > 0 Then
                    ReDim Preserve aryPickRendProv(j + 1)
                End If
                aryPickRendProv(j).NameID = aryPickPhyFac(i).NameID
                aryPickRendProv(j).ID = aryPickPhyFac(i).ID
                aryPickRendProv(j).Name = aryPickPhyFac(i).Name
                aryPickRendProv(j).IDCd = aryPickPhyFac(i).IDCd
                j = j + 1
            End If

            If aryPhyFac(i).kPFAType.Trim.ToUpper = "GENERAL" Or aryPhyFac(i).kPFAType.Trim.ToUpper = "FACILITY" Then
                If k > 0 Then
                    ReDim Preserve aryPickFacProv(k + 1)
                End If
                aryPickFacProv(j).NameID = aryPickPhyFac(i).NameID
                aryPickFacProv(j).ID = aryPickPhyFac(i).ID
                aryPickFacProv(j).Name = aryPickPhyFac(i).Name
                aryPickFacProv(j).IDCd = aryPickPhyFac(i).IDCd
                k = k + 1
            End If

            If aryPhyFac(i).kPFAType.Trim.ToUpper = "GENERAL" Or aryPhyFac(i).kPFAType.Trim.ToUpper = "BILLING" Then
                If m > 0 Then
                    ReDim Preserve aryPickBillProv(m + 1)
                End If
                aryPickBillProv(j).NameID = aryPickPhyFac(i).NameID
                aryPickBillProv(j).ID = aryPickPhyFac(i).ID
                aryPickBillProv(j).Name = aryPickPhyFac(i).Name
                aryPickBillProv(j).IDCd = aryPickPhyFac(i).IDCd
                m = m + 1
            End If
        Next

    End Function
    Private Sub PerformLogicBindings()

    End Sub
End Class
