Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection
Public Class cusBehaviorBillGroups

    Friend WithEvents oMainForm As PPSDotNet.Form1
    Private oBillGroups As cntBillGroups

    'Data Adapters
    Friend daGroup As New OdbcDataAdapter
    Friend daMembers As New OdbcDataAdapter

    'Data Sets
    Friend dsGroup As New DataSet
    Friend dsMembers As New DataSet

    'Connections
    Private GroupConnection As New OdbcConnection(strconn)
    Private MembersConnection As New OdbcConnection(strconn)

    'ODBC Commands
    Private GroupCmd As OdbcCommand
    Private MembersCmd As OdbcCommand
    Private GroupInsertCmd As OdbcCommand
    Private GroupUpdateCommand As OdbcCommand
    Private GroupDeleteCommand As OdbcCommand
    Private MembersInsertCommand As OdbcCommand
    Private MembersUpdateCommand As OdbcCommand
    Private MembersDeleteCommand As OdbcCommand

    'ODBC Transactions
    Dim GroupTrans As OdbcTransaction
    Dim MembersTrans As OdbcTransaction

    'Transaction Flags
    Private MembersTransCommitted As Boolean
    Private GroupTransCommitted As Boolean


    Friend inedit As Boolean
    Private LoadingForm As Boolean = True
    Friend dg1Query, dg2Query As String
    Private CanInsertGroups As Boolean
    Private CanEditGroups As Boolean
    Private CanDeleteGroups As Boolean
    'Private HasGroupOptions As Boolean
    'Private HasGroupCustom As Boolean
    Private CanInsertMembers As Boolean
    Private CanEditMembers As Boolean
    Private CanDeleteMembers As Boolean
    'Private HasMembersOptions As Boolean
    'Private HasMembersCustom As Boolean
    Friend Structure struProviders
        Friend ProvName As String
        Friend ProvKey As Integer
        Friend ProvNo As String
    End Structure
    Friend AllProviders(0) As struProviders
    Friend UnitTypeRay(0) As String
    Friend FundSrcRay(0) As String
    Friend BillFreqRay(0) As String
    Friend ProgTypeRay(0) As String
    Friend AllStaffTable As New DataTable
    Friend AllProvidersTable As New DataTable
    Friend ProductCodeTable As New DataTable
    Friend UnitTypeTable As New DataTable
    Friend ProgTypeTable As New DataTable
    Friend FundSrcTable As New DataTable
    Friend BillFreqTable As New DataTable

    Friend Sub ActionOnBillGroups_Load(ByRef oCtrl As cntBillGroups, ByRef oForm As PPSDotNet.Form1)

        oBillGroups = oCtrl
        oMainForm = oForm

        If LoadingForm Then
            LoadingForm = False
            ' Bind the various container controls 
            ' to procedures of this class
            '------------------------------------
            PerformLogicBindings()

            LoadArrays()
            PopulateComboBoxes()
            LoadMembersData()
            FormatContainer()

        Else
            StartGroupTransaction()
            StartMembersTransaction()
        End If

        oBillGroups.Visible = True
        oBillGroups.btnSpellChkr.Enabled = False


    End Sub 'ActionOnBillGroups_Load

    Private Sub FormatContainer()

        With oBillGroups
            .Visible = False
            .btnSpellChkr.Enabled = False
            MembersTransCommitted = True
            GroupTransCommitted = True

            CanInsertGroups = permitted("group_attend", "Insert")
            CanEditGroups = permitted("group_attend", "Update")
            CanDeleteGroups = permitted("group_attend", "Delete")

            CanInsertMembers = permitted("enroll", "Insert")
            CanEditMembers = permitted("enroll", "Update")
            CanDeleteMembers = permitted("enroll", "Delete")

            .GSel1.HasOptions = CanEditGroups 'And this.hasoptions
            .GSel1.HasCustom = CanEditGroups '.and.this.hascustom 


            'Set up datagrid 1

            ' 0. title, 
            ' 1. subtitle, 
            ' 2. progloc, 
            ' 3. start, 
            ' 4. endd, 
            ' 5. group_attend.prov_key, 
            ' 6. resp_key, 
            ' 7. isnull(provider.name,'') as provname, 
            ' 8. isnull(rtrim(staff.llast)+', '+staff.ffirst,'') as stafname, 
            ' 9. case when group_attend.prov_key>0 then provider.providerno else staff.bilprovrid end as providercode, 
            '10. ru, 
            '11. reascomp, 
            '12. status, 
            '13. enroltype, 
            '14. group_attend.notes, 
            '15. bilapproved, 
            '16. bildollaralloc, 
            '17. bildollarapprvd, 
            '18. bilunitcost, 
            '19. bilunitmsur, 
            '20. bilfreq, 
            '21. bilfundsrc, 
            '22. bilprocedu,
            '23. bilproduct, 
            '24. bilprocmodi, 
            '25. bilprockey, 
            '26. groupat_key 

            Dim ts1 As New DataGridTableStyle
            ts1.PreferredRowHeight = 30
            ts1.MappingName = "Group"
            Dim myDataCol3 As New DataGridTextBoxColumn

            FormatGsel("Group", .GSel1)

            With ts1.GridColumnStyles
                ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(0)
                    .HeaderText = "Group Name"
                    .MappingName = "title"
                    .Width = 0.4 * oBillGroups.GSel1.DataGrid.Width '50 '.Gsel1.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(1)
                    .HeaderText = "Optional Sub-Title"
                    .MappingName = "subtitle"
                    .Width = 0.3 * oBillGroups.Gsel1.DataGrid.Width '50 '.Gsel1.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(2)
                    .HeaderText = "Location"
                    .MappingName = "progloc"
                    .Width = 0.2 * oBillGroups.Gsel1.DataGrid.Width '50 '.Gsel1.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts1.GridColumnStyles.Add(myDataCol3)
                oBillGroups.Gsel1.DataGrid.TableStyles.Add(ts1)
            End With
            .GSel1.DataGrid.CaptionVisible = False

            .Gsel1.gInsert.Enabled = CanInsertGroups
            .Gsel1.gEdit.Enabled = CanEditGroups
            .Gsel1.gDelete.Enabled = CanDeleteGroups
            .Gsel1.gInsert.Visible = True
            .Gsel1.gEdit.Visible = True
            .Gsel1.gDelete.Visible = True
            .Gsel1.gOK.Visible = False
            .Gsel1.gCancel.Visible = False


            ' 0. title, 
            ' 1. subtitle, 
            ' 2. progloc, 
            ' 3. start, 
            ' 4. endd, 
            ' 5. group_attend.prov_key, 
            ' 6. resp_key, 
            '.Combo1.DataBindings.Add("Text", dsGroup, "Group.provname")' 7. isnull(provider.name,'') as provname, 
            '.Combo1.DataBindings.Add("Text", dsGroup, "Group.stafname")' 8. isnull(rtrim(staff.llast)+', '+staff.ffirst,'') as stafname, 
            '.Text1.DataBindings.Add("Text", dsGroup, "Group.providercode") ' 9. case when group_attend.prov_key>0 then provider.providerno else staff.bilprovrid end as providercode, 
            '10. ru, 
            '11. reascomp, 
            .progtype_Combo.DataBindings.Add("Text", dsGroup, "Group.status") '12. status, 
            '13. enroltype, 
            '14. group_attend.notes, 
            '15. bilapproved, 
            '16. bildollaralloc, 
            '17. bildollarapprvd, 
            .Text5.DataBindings.Add("Text", dsGroup, "Group.bilunitcost") '18. bilunitcost, 
            '19. bilunitmsur, 
            '20. bilfreq, 
            '21. bilfundsrc, 
            '22. bilprocedu,
            '23. bilproduct, 
            '24. bilprocmodi, 
            '25. bilprockey, 
            '26. groupat_key 


            .Gsel2.DataGrid.DataSource = dsMembers
            .Gsel2.DataGrid.DataMember = "Members"

            'Set up datagrid 2

            ' 0. rtrim(clients.lname)+', '+rtrim(rtrim(clients.fname)+' '+clients.mname) as clifullname, 
            ' 1. start, 
            ' 2. endd, 
            ' 3. str(bildollaralloc,9,2) as bildollaralloc, 
            ' 4. isnull((SELECT TOP 1 OBJNO FROM SERVOBJ WHERE SERVOBJ.ENROLL_KEY=ENROLL.ENROLL_KEY ),'      ') AS SERVOBJNO, 
            ' 5. enroll.client_key, 
            ' 6. title, 
            ' 7. progloc, 
            ' 8. prov_key, 
            ' 9. enroll.resp_key, 
            '10. ru, 
            '11. status, 
            '12. enroltype, 
            '13. bildollarapprvd, 
            '14. bilunitcost, 
            '15. bilunitmsur, 
            '16. bilfreq, 
            '17. bilfundsrc, 
            '18. bilprocedu, 
            '19. bilproduct, 
            '20. bilapproved, 
            '21. bilprocmodi, 
            '22. subtitle, 
            '23. enroll_key from enroll 

            Dim ts2 As New DataGridTableStyle
            ts2.PreferredRowHeight = 30
            ts2.MappingName = "Members"
            Dim myDataCol1 As New DataGridComboBoxColumn
            Dim myDataCol6 As New DataGridTextBoxColumn

            FormatGsel("Members", .GSel2)

            Dim z As Integer
            For z = 0 To allClient.GetUpperBound(0)
                myDataCol1.ComboBox.Items.Add(allClient(z).clifull)
            Next

            myDataCol1.ComboBox.Name = "CliName"
            myDataCol1.ComboBox.Height = (0.5 * myDataCol1.ComboBox.Height) + myDataCol1.ComboBox.Height
            myDataCol1.ComboBox.Width = 0.35 * oBillGroups.Gsel2.DataGrid.Width
            'ts2.GridColumnStyles.Add(myDataCol1)

            With ts2.GridColumnStyles
                ts2.GridColumnStyles.Add(myDataCol1)
                With .Item(0)
                    .HeaderText = "Group Members"
                    .MappingName = "clifullname"
                    .Width = 0.3 * oBillGroups.Gsel2.DataGrid.Width '50 '.Gsel2.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts2.GridColumnStyles.Add(New DataGridDatePickerColumn)
                With .Item(1)
                    .HeaderText = "Start Date"
                    .MappingName = "start"
                    .Width = 0.15 * oBillGroups.Gsel2.DataGrid.Width '50 '.Gsel2.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts2.GridColumnStyles.Add(New DataGridDatePickerColumn)
                With .Item(2)
                    .HeaderText = "End Date"
                    .MappingName = "endd"
                    .Width = 0.15 * oBillGroups.Gsel2.DataGrid.Width '50 '.Gsel2.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts2.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(3)
                    .HeaderText = "Allocated Amount"
                    .MappingName = "bildollaralloc"
                    .Width = 0.15 * oBillGroups.Gsel2.DataGrid.Width '50 '.Gsel2.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts2.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(4)
                    .HeaderText = "Serv Obj #"
                    .MappingName = "SERVOBJNO"
                    .Width = 0.2 * oBillGroups.Gsel2.DataGrid.Width '50 '.Gsel2.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts2.GridColumnStyles.Add(myDataCol6)
                oBillGroups.Gsel2.DataGrid.TableStyles.Add(ts2)
            End With
            .Gsel2.DataGrid.CaptionVisible = False

            .Gsel2.gInsert.Enabled = dsGroup.Tables(0).Rows.Count > 0 And CanInsertMembers
            .Gsel2.gEdit.Enabled = dsGroup.Tables(0).Rows.Count > 0 And CanEditMembers
            .Gsel2.gDelete.Enabled = dsGroup.Tables(0).Rows.Count > 0 And CanDeleteMembers
            .Gsel2.gInsert.Visible = True
            .Gsel2.gEdit.Visible = True
            .Gsel2.gDelete.Visible = True
            .Gsel2.gOK.Visible = False
            .Gsel2.gCancel.Visible = False

            'thisform.gsel2.columncontrols[1]="clipicker2"
            'thisform.gsel2.columncontrols[2]="datebox"
            'thisform.gsel2.columncontrols[3]="datebox"
            'thisform.gsel2.columncontrols[4]="textbox"
            'thisform.gsel2.columncontrols[5]="textbox"
            LoadingForm = False
            ComboSet()
            EnablerG1(False)
            EnablerG2(False)
            .Gsel1.DataGrid.ReadOnly = True
            .Gsel1.DataGrid.AllowNavigation = True
            .Gsel2.DataGrid.ReadOnly = True
            .Gsel2.DataGrid.AllowNavigation = True
        End With 'oBillGroups

    End Sub

    Private Sub PopulateComboBoxes()

        With oBillGroups
            Dim r As Integer
            AllProvidersTable.Columns.Add("ProvName")
            AllProvidersTable.Columns.Add("ProvKey")
            For r = 0 To AllProviders.GetUpperBound(0)
                AllProvidersTable.Rows.Add(New Object() {AllProviders(r).ProvName, AllProviders(r).ProvKey})
            Next
            .Combo1.DataSource = AllProvidersTable
            .Combo1.DisplayMember = "ProvName"
            .Combo1.ValueMember = "ProvKey"
            .Combo7.DataSource = AllProvidersTable
            .Combo7.DisplayMember = "ProvName"
            .Combo7.ValueMember = "ProvKey"

            AllStaffTable.Columns.Add("StaffName")
            AllStaffTable.Columns.Add("StaffKey")
            For r = 0 To allStaff.GetUpperBound(0)
                AllStaffTable.Rows.Add(New Object() {allStaff(r).StaffName, allStaff(r).StaffKey})
            Next
            .Combo2.DataSource = AllStaffTable
            .Combo2.DisplayMember = "StaffName"
            .Combo2.ValueMember = "StaffKey"

            UnitTypeTable.Columns.Add("UnitType")
            For r = 0 To UnitTypeRay.GetUpperBound(0)
                UnitTypeTable.Rows.Add(New Object() {UnitTypeRay(r)})
            Next
            .Combo3.DataSource = UnitTypeTable
            .Combo3.DisplayMember = "UnitType"

            ProgTypeTable.Columns.Add("ProgType")
            For r = 0 To ProgTypeRay.GetUpperBound(0)
                ProgTypeTable.Rows.Add(New Object() {ProgTypeRay(r)})
            Next
            .progtype_Combo.DisplayMember = "ProgType"

            FundSrcTable.Columns.Add("FundSrc")
            For r = 0 To FundSrcRay.GetUpperBound(0)
                FundSrcTable.Rows.Add(New Object() {FundSrcRay(r)})
            Next
            .Combo4.DisplayMember = "FundSrc"

            BillFreqTable.Columns.Add("BillFreq")
            For r = 0 To BillFreqRay.GetUpperBound(0)
                BillFreqTable.Rows.Add(New Object() {BillFreqRay(r)})
            Next
            .Combo5.DisplayMember = "BillFreq"

            'Public Structure struProductCodes
            '    Public ProcDescription As String
            '    Public ProcCode As String
            '    Public ProcProductCode As String
            '    Public ProcModifer As String
            '    Public ProcCharge As Integer
            '    Public ProcID As Integer
            'End Structure
            'Public ProductCodes(0) As struProductCodes
            ProductCodeTable.Columns.Add("ProcDescription")
            ProductCodeTable.Columns.Add("ProcCode")
            ProductCodeTable.Columns.Add("ProcProductCode")
            ProductCodeTable.Columns.Add("ProcModifer")
            ProductCodeTable.Columns.Add("ProcCharge")
            ProductCodeTable.Columns.Add("ProcID")
            Dim wrkStr(97) As Char
            'thisform.productcodes[z,1]=padr(orays.fields(0).value,50)+" "+padr(orays.fields(1).value,10)+" "+padr(orays.fields(2).value,18)+" "
            '+padr(iif(isnull(orays.fields(3).value),"",orays.fields(3).value),8)+" "+str(orays.fields(4).value,9,2)
            Dim k As Integer
            For r = 0 To ProductCodes.GetUpperBound(0)
                For k = 0 To 97
                    wrkStr(k) = " "
                Next
                For k = 0 To ProductCodes(r).ProcDescription.Length - 1
                    wrkStr(k) = ProductCodes(r).ProcDescription.Substring(k, 1)
                Next
                For k = 0 To ProductCodes(r).ProcCode.Length - 1
                    wrkStr(k + 51) = ProductCodes(r).ProcCode.Substring(k, 1)
                Next
                For k = 0 To ProductCodes(r).ProcProductCode.Length - 1
                    wrkStr(k + 62) = ProductCodes(r).ProcProductCode.Substring(k, 1)
                Next
                If Not ProductCodes(r).ProcModifer.Equals(System.DBNull.Value) Then
                    For k = 0 To ProductCodes(r).ProcModifer.Length - 1
                        wrkStr(k + 81) = ProductCodes(r).ProcModifer.Substring(k, 1)
                    Next
                End If
                For k = 0 To ProductCodes(r).ProcCharge.ToString.Length - 1
                    wrkStr(k + 89) = ProductCodes(r).ProcCharge.ToString.Substring(k, 1)
                Next
                Dim wrkStr2 As String = ""
                For k = 0 To 97
                    wrkStr2 = wrkStr2 + wrkStr(k)
                Next
                ProductCodeTable.Rows.Add(New Object() {wrkStr2.ToString, ProductCodes(r).ProcCode, ProductCodes(r).ProcProductCode, ProductCodes(r).ProcModifer, ProductCodes(r).ProcCharge, ProductCodes(r).ProcID})
            Next
            .Combo6.DataSource = ProductCodeTable
            .Combo6.DisplayMember = "ProcDescription"
            .Combo6.ValueMember = "ProcID"

            LoadGroupData()
            .Gsel1.DataGrid.DataSource = dsGroup
            .Gsel1.DataGrid.DataMember = "Group"
        End With 'oBillGroups

    End Sub 'PopulateComboBoxes
    Private Sub StartGroupTransaction()
        GetGroupConnection()
        GroupTrans = GroupConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        GroupCmd.Transaction = GroupTrans
        GroupTransCommitted = False
    End Sub
    Private Sub LoadGroupData()
        If GroupTransCommitted Then
            StartGroupTransaction()
        End If
        ' 0. title, 
        ' 1. subtitle, 
        ' 2. progloc, 
        ' 3. start, 
        ' 4. endd, 
        ' 5. group_attend.prov_key, 
        ' 6. resp_key, 
        ' 7. isnull(provider.name,'') as provname, 
        ' 8. isnull(rtrim(staff.llast)+', '+staff.ffirst,'') as stafname, 
        ' 9. case when group_attend.prov_key>0 then provider.providerno else staff.bilprovrid end as providercode, 
        '10. ru, 
        '11. reascomp, 
        '12. status, 
        '13. enroltype, 
        '14. group_attend.notes, 
        '15. bilapproved, 
        '16. bildollaralloc, 
        '17. bildollarapprvd, 
        '18. bilunitcost, 
        '19. bilunitmsur, 
        '20. bilfreq, 
        '21. bilfundsrc, 
        '22. bilprocedu,
        '23. bilproduct, 
        '24. bilprocmodi, 
        '25. bilprockey, 
        '26. groupat_key 
        Dim tq As String
        tq = "select title, subtitle, progloc, start, endd, group_attend.prov_key, resp_key, isnull(provider.name,'') as provname, isnull(rtrim(staff.llast)+', '+staff.ffirst,'') as stafname, case when group_attend.prov_key>0 then provider.providerno "
        tq = tq + "else staff.bilprovrid end as providercode, ru, reascomp, status, enroltype, group_attend.notes, bilapproved, bildollaralloc, bildollarapprvd, bilunitcost, bilunitmsur, bilfreq, bilfundsrc, bilprocedu"
        tq = tq + ", bilproduct, bilprocmodi, bilprockey, groupat_key from group_attend left outer join staff on group_attend.resp_key=staff.staff_key left outer join provider on group_attend.prov_key=provider.prov_key order by title"
        Try
            GroupCmd.CommandText = tq
            daGroup.SelectCommand = GroupCmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daGroup)
            'dimension this.dontpostcol[this.postcols]
            'this.dontpostcol(7)=True 'this.dontpostcol[8]=.t.
            'this.dontpostcol(8)=True ' this.dontpostcol[9]=.t.
            'this.dontpostcol(9)=True  'this.dontpostcol[10]=.t.

            daGroup.Fill(dsGroup, "Group")
            Try
                daGroup.InsertCommand = cb.GetInsertCommand()
            Catch ex As Exception
                MsgBox("Unable to create Insert Command for Group")
            End Try
            Try
                daGroup.UpdateCommand = cb.GetUpdateCommand()
            Catch ex As Exception
                tq = "UPDATE GROUP_ATTEND SET TITLE=?, SUBTITLE=?, PROGLOC=?, START=?, ENDD=?, PROV_KEY=?, RESP_KEY=?, RU=?, REASCOMP=?, STATUS=?, ENROLTYPE=?, NOTES=?, BILAPPROVED=?, BILDOLLARALLOC=?, BILDOLLARAPPRVD=?, BILUNITCOST=?, BILUNITMSUR=?, BILFREQ=?, BILFUNDSRC=?, BILPROCEDU=?, BILPRODUCT=?, BILPROCMODI=?, BILPROCKEY=? "
                tq = tq + "WHERE  GROUPAT_KEY=?"
                daGroup.UpdateCommand = New OdbcCommand(tq, GroupConnection)
                ' 0. TITLE, 
                daGroup.UpdateCommand.Parameters.Add("@TITLE", OdbcType.Char)
                daGroup.UpdateCommand.Parameters(0).SourceColumn = "TITLE"
                ' 1. SUBTITLE, 
                daGroup.UpdateCommand.Parameters.Add("@SUBTITLE", OdbcType.Char)
                daGroup.UpdateCommand.Parameters(1).SourceColumn = "SUBTITLE"
                ' 2. PROGLOC, 
                daGroup.UpdateCommand.Parameters.Add("@PROGLOC", OdbcType.Char)
                daGroup.UpdateCommand.Parameters(2).SourceColumn = "PROGLOC"
                ' 3. START, 
                daGroup.UpdateCommand.Parameters.Add("@START", OdbcType.DateTime)
                daGroup.UpdateCommand.Parameters(3).SourceColumn = "START"
                ' 4. ENDD, 
                daGroup.UpdateCommand.Parameters.Add("@ENDD", OdbcType.DateTime)
                daGroup.UpdateCommand.Parameters(4).SourceColumn = "ENDD"
                ' 5. PROV_KEY, 
                daGroup.UpdateCommand.Parameters.Add("@PROV_KEY", OdbcType.Int)
                daGroup.UpdateCommand.Parameters(5).SourceColumn = "PROV_KEY"
                ' 6. RESP_KEY, 
                daGroup.UpdateCommand.Parameters.Add("@RESP_KEY", OdbcType.Int)
                daGroup.UpdateCommand.Parameters(6).SourceColumn = "RESP_KEY"
                '10. RU, 
                daGroup.UpdateCommand.Parameters.Add("@RU", OdbcType.Char)
                daGroup.UpdateCommand.Parameters(7).SourceColumn = "RU"
                '11. REASCOMP, 
                daGroup.UpdateCommand.Parameters.Add("@REASCOMP", OdbcType.Char)
                daGroup.UpdateCommand.Parameters(8).SourceColumn = "REASCOMP"
                '12. STATUS, 
                daGroup.UpdateCommand.Parameters.Add("@STATUS", OdbcType.Char)
                daGroup.UpdateCommand.Parameters(9).SourceColumn = "STATUS"
                '13. ENROLTYPE, 
                daGroup.UpdateCommand.Parameters.Add("@ENROLTYPE", OdbcType.Char)
                daGroup.UpdateCommand.Parameters(10).SourceColumn = "ENROLTYPE"
                '14. NOTES, 
                daGroup.UpdateCommand.Parameters.Add("@NOTES", OdbcType.Char)
                daGroup.UpdateCommand.Parameters(11).SourceColumn = "NOTES"
                '15. BILAPPROVED, 
                daGroup.UpdateCommand.Parameters.Add("@BILAPPROVED", OdbcType.Bit)
                daGroup.UpdateCommand.Parameters(12).SourceColumn = "BILAPPROVED"
                '16. BILDOLLARALLOC, 
                daGroup.UpdateCommand.Parameters.Add("@BILDOLLARALLOC", OdbcType.Decimal)
                daGroup.UpdateCommand.Parameters(13).SourceColumn = "BILDOLLARALLOC"
                '17. BILDOLLARAPPRVD, 
                daGroup.UpdateCommand.Parameters.Add("@BILDOLLARAPPRVD", OdbcType.Decimal)
                daGroup.UpdateCommand.Parameters(14).SourceColumn = "BILDOLLARAPPRVD"
                '18. BILUNITCOST, 
                daGroup.UpdateCommand.Parameters.Add("@BILUNITCOST", OdbcType.Decimal)
                daGroup.UpdateCommand.Parameters(15).SourceColumn = "BILUNITCOST"
                '19. BILUNITMSUR, 
                daGroup.UpdateCommand.Parameters.Add("@BILUNITMSUR", OdbcType.Char)
                daGroup.UpdateCommand.Parameters(16).SourceColumn = "BILUNITMSUR"
                '20. BILFREQ, 
                daGroup.UpdateCommand.Parameters.Add("@BILFREQ", OdbcType.Char)
                daGroup.UpdateCommand.Parameters(17).SourceColumn = "BILFREQ"
                '21. BILFUNDSRC, 
                daGroup.UpdateCommand.Parameters.Add("@BILFUNDSRC", OdbcType.Char)
                daGroup.UpdateCommand.Parameters(18).SourceColumn = "BILFUNDSRC"
                '22. BILPROCEDU,
                daGroup.UpdateCommand.Parameters.Add("@BILPROCEDU", OdbcType.Char)
                daGroup.UpdateCommand.Parameters(19).SourceColumn = "BILPROCEDU"
                '23. BILPRODUCT, 
                daGroup.UpdateCommand.Parameters.Add("@BILPRODUCT", OdbcType.Char)
                daGroup.UpdateCommand.Parameters(20).SourceColumn = "BILPRODUCT"
                '24. BILPROCMODI, 
                daGroup.UpdateCommand.Parameters.Add("@BILPROCMODI", OdbcType.Char)
                daGroup.UpdateCommand.Parameters(21).SourceColumn = "BILPROCMODI"
                '25. BILPROCKEY, 
                daGroup.UpdateCommand.Parameters.Add("@BILPROCKEY", OdbcType.Int)
                daGroup.UpdateCommand.Parameters(22).SourceColumn = "BILPROCKEY"
                '26. GROUPAT_KEY
                daGroup.UpdateCommand.Parameters.Add("@GROUPAT_KEY", OdbcType.Int)
                daGroup.UpdateCommand.Parameters(23).SourceColumn = "GROUPAT_KEY"
                daGroup.UpdateCommand.Transaction = daGroup.InsertCommand.Transaction
            End Try
            Try
                daGroup.DeleteCommand = cb.GetDeleteCommand()
            Catch ex As Exception
                daGroup.DeleteCommand = New OdbcCommand("DELETE GROUP_ATTEND WHERE GROUPAT_KEY = ?", GroupConnection)
                daGroup.DeleteCommand.Parameters.Add("@GROUPAT_KEY", OdbcType.Int)
                daGroup.DeleteCommand.Parameters(0).Value = "GROUPAT_KEY"
                daGroup.DeleteCommand.Transaction = daGroup.InsertCommand.Transaction
            End Try
        Catch ex As Exception
            MsgBox("Error: Unable to access PPSREPO table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select PPSREPO")
        End Try
        '* 23. bilproduct, 
        '* 24. bilprocmodi, 
        'if not (""=trim(thisform.gsel1.dataray[max(1,thisform.gsel1.list.listindex),24]) 
        'and ""=trim(thisform.gsel1.dataray[max(1,thisform.gsel1.list.listindex),25]))
        With oBillGroups
            If dsGroup.Tables(0).Rows.Count > 0 Then
                If Not ("" = dsGroup.Tables(0).Rows(IIf(.GSel1.DataGrid.CurrentRowIndex > 0, .GSel1.DataGrid.CurrentRowIndex, 0))(23).Trim) _
                   And "" = dsGroup.Tables(0).Rows(IIf(.GSel1.DataGrid.CurrentRowIndex > 0, .GSel1.DataGrid.CurrentRowIndex, 0))(24) Then
                    .Check1.Checked = True
                Else
                    .Check1.Checked = False
                End If
            Else
                .Check1.Checked = False
            End If
        End With 'oBillGroups

    End Sub
    Private Sub StartMembersTransaction()
        GetMembersConnection()
        MembersTrans = MembersConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        MembersCmd.Transaction = MembersTrans
        MembersTransCommitted = False
    End Sub
    Private Sub LoadMembersData()
        If MembersTransCommitted Then
            StartMembersTransaction()
        End If
        Dim tq As String
        ' 0. rtrim(clients.lname)+', '+rtrim(rtrim(clients.fname)+' '+clients.mname) as clifullname, 
        ' 1. start, 
        ' 2. endd, 
        ' 3. str(bildollaralloc,9,2) as bildollaralloc, 
        ' 4. isnull((SELECT TOP 1 OBJNO FROM SERVOBJ WHERE SERVOBJ.ENROLL_KEY=ENROLL.ENROLL_KEY ),'      ') AS SERVOBJNO, 
        ' 5. enroll.client_key, 
        ' 6. title, 
        ' 7. progloc, 
        ' 8. prov_key, 
        ' 9. enroll.resp_key, 
        '10. ru, 
        '11. status, 
        '12. enroltype, 
        '13. bildollarapprvd, 
        '14. bilunitcost, 
        '15. bilunitmsur, 
        '16. bilfreq, 
        '17. bilfundsrc, 
        '18. bilprocedu, 
        '19. bilproduct, 
        '20. bilapproved, 
        '21. bilprocmodi, 
        '22. subtitle, 
        '23. enroll_key from enroll 

        'tq = "select rtrim(clients.lname)+', '+rtrim(rtrim(clients.fname)+' '+clients.mname) as clifullname, start, endd, str(bildollaralloc,9,2) as bildollaralloc, isnull((SELECT TOP 1 OBJNO FROM SERVOBJ WHERE SERVOBJ.ENROLL_KEY=ENROLL."
        tq = "select rtrim(clients.lname)+', '+rtrim(rtrim(clients.fname)+' '+clients.mname) as clifullname, start, endd, bildollaralloc, isnull((SELECT TOP 1 OBJNO FROM SERVOBJ WHERE SERVOBJ.ENROLL_KEY=ENROLL."
        tq = tq + "ENROLL_KEY ),'      ') AS SERVOBJNO, enroll.client_key, title, progloc, prov_key, enroll.resp_key, ru, status, enroltype, bildollarapprvd, "
        tq = tq + "bilunitcost, bilunitmsur, bilfreq, bilfundsrc, bilprocedu, bilproduct, bilapproved, bilprocmodi, subtitle, enroll_key from enroll join clients on enroll.client_key=clients.client_key where enroll_key = "
        Dim LookUpKey As String
        If dsGroup.Tables(0).Rows.Count > 0 Then
            LookUpKey = dsGroup.Tables(0).Rows(IIf(oBillGroups.GSel1.DataGrid.CurrentRowIndex > 0, _
                                                   oBillGroups.GSel1.DataGrid.CurrentRowIndex, _
                                                   0) _
                                               )(26).ToString.Trim
        Else
            LookUpKey = "-9999"
        End If
        'tq = tq + IIf(dsGroup.Tables(0).Rows.Count > 0, dsGroup.Tables(0).Rows(IIf(Me.Gsel1.DataGrid.CurrentRowIndex > 0, Me.Gsel1.DataGrid.CurrentRowIndex, 0))(26).ToString.Trim, "0")
        tq = tq + LookUpKey
        'ltrim(str(thisform.gsel1.dataray[max(1,thisform.gsel1.list.listindex),alen(thisform.gsel1.dataray,2)]))
        Try
            MembersCmd.CommandText = tq
            daMembers.SelectCommand = MembersCmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daMembers)
            'oConnection.begintransaction()
            daMembers.Fill(dsMembers, "Members")
            'thisform.gsel2.dontpostcol[1]=.t.
            'thisform.gsel2.dontpostcol[5]=.t.
            Try
                daMembers.InsertCommand = cb.GetInsertCommand()
            Catch ex As Exception
                MsgBox("Unable to create Insert Command for Enroll")
            End Try
            Try
                daMembers.UpdateCommand = cb.GetUpdateCommand()
            Catch ex As Exception
                tq = "UPDATE ENROLL SET START=?, ENDD=?, BILDOLLARALLOC=?, CLIENT_KEY=?, TITLE=?, PROGLOC=?, PROV_KEY=?, ENROLL.RESP_KEY=?, RU=?, STATUS=?, ENROLTYPE=?, BILDOLLARAPPRVD=?, BILUNITCOST=?, BILUNITMSUR=?, BILFREQ=?, BILFUNDSRC=?, BILPROCEDU=?, BILPRODUCT=?, BILAPPROVED=?, BILPROCMODI=?, SUBTITLE=?, "
                tq = tq + "WHERE ENROLL_KEY=?"
                daMembers.UpdateCommand = New OdbcCommand(tq, MembersConnection)
                ' 1. START, 
                daMembers.UpdateCommand.Parameters.Add("@START", OdbcType.DateTime)
                daMembers.UpdateCommand.Parameters(0).SourceColumn = "START"
                ' 2. ENDD, 
                daMembers.UpdateCommand.Parameters.Add("@ENDD", OdbcType.DateTime)
                daMembers.UpdateCommand.Parameters(1).SourceColumn = "ENDD"
                ' 3. BILDOLLARALLOC, 
                daMembers.UpdateCommand.Parameters.Add("@BILDOLLARALLOC", OdbcType.Decimal)
                daMembers.UpdateCommand.Parameters(2).SourceColumn = "BILDOLLARALLOC"
                ' 5. CLIENT_KEY, 
                daMembers.UpdateCommand.Parameters.Add("@CLIENT_KEY", OdbcType.Int)
                daMembers.UpdateCommand.Parameters(3).SourceColumn = "CLIENT_KEY"
                ' 6. TITLE, 
                daMembers.UpdateCommand.Parameters.Add("@TITLE", OdbcType.Char)
                daMembers.UpdateCommand.Parameters(4).SourceColumn = "TITLE"
                ' 7. PROGLOC, 
                daMembers.UpdateCommand.Parameters.Add("@PROGLOC", OdbcType.Char)
                daMembers.UpdateCommand.Parameters(5).SourceColumn = "PROGLOC"
                ' 8. PROV_KEY, 
                daMembers.UpdateCommand.Parameters.Add("@PROV_KEY", OdbcType.Int)
                daMembers.UpdateCommand.Parameters(6).SourceColumn = "PROV_KEY"
                ' 9. RESP_KEY, 
                daMembers.UpdateCommand.Parameters.Add("@RESP_KEY", OdbcType.Int)
                daMembers.UpdateCommand.Parameters(7).SourceColumn = "RESP_KEY"
                '10. RU, 
                daMembers.UpdateCommand.Parameters.Add("@RU", OdbcType.Char)
                daMembers.UpdateCommand.Parameters(8).SourceColumn = "RU"
                '11. STATUS, 
                daMembers.UpdateCommand.Parameters.Add("@STATUS", OdbcType.Char)
                daMembers.UpdateCommand.Parameters(9).SourceColumn = "STATUS"
                '12. ENROLTYPE, 
                daMembers.UpdateCommand.Parameters.Add("@ENROLTYPE", OdbcType.Char)
                daMembers.UpdateCommand.Parameters(10).SourceColumn = "ENROLTYPE"
                '13. BILDOLLARAPPRVD, 
                daMembers.UpdateCommand.Parameters.Add("@BILDOLLARAPPRVD", OdbcType.Decimal)
                daMembers.UpdateCommand.Parameters(11).SourceColumn = "BILDOLLARAPPRVD"
                '14. BILUNITCOST, 
                daMembers.UpdateCommand.Parameters.Add("@BILUNITCOST", OdbcType.Decimal)
                daMembers.UpdateCommand.Parameters(12).SourceColumn = "BILUNITCOST"
                '15. BILUNITMSUR, 
                daMembers.UpdateCommand.Parameters.Add("@BILUNITMSUR", OdbcType.Char)
                daMembers.UpdateCommand.Parameters(13).SourceColumn = "BILUNITMSUR"
                '16. BILFREQ, 
                daMembers.UpdateCommand.Parameters.Add("@BILFREQ", OdbcType.Char)
                daMembers.UpdateCommand.Parameters(14).SourceColumn = "BILFREQ"
                '17. BILFUNDSRC, 
                daMembers.UpdateCommand.Parameters.Add("@BILFUNDSRC", OdbcType.Char)
                daMembers.UpdateCommand.Parameters(15).SourceColumn = "BILFUNDSRC"
                '18. BILPROCEDU, 
                daMembers.UpdateCommand.Parameters.Add("@BILPROCEDU", OdbcType.Char)
                daMembers.UpdateCommand.Parameters(16).SourceColumn = "BILPROCEDU"
                '19. BILPRODUCT, 
                daMembers.UpdateCommand.Parameters.Add("@BILPRODUCT", OdbcType.Char)
                daMembers.UpdateCommand.Parameters(17).SourceColumn = "BILPRODUCT"
                '20. BILAPPROVED, 
                daMembers.UpdateCommand.Parameters.Add("@BILAPPROVED", OdbcType.Bit)
                daMembers.UpdateCommand.Parameters(18).SourceColumn = "BILAPPROVED"
                '21. BILPROCMODI, 
                daMembers.UpdateCommand.Parameters.Add("@BILPROCMODI", OdbcType.Char)
                daMembers.UpdateCommand.Parameters(19).SourceColumn = "BILPROCMODI"
                '22. SUBTITLE, 
                daMembers.UpdateCommand.Parameters.Add("@SUBTITLE", OdbcType.Char)
                daMembers.UpdateCommand.Parameters(20).SourceColumn = "SUBTITLE"
                '23. ENROLL_KEY FROM ENROLL 
                daMembers.UpdateCommand.Parameters.Add("@ENROLL_KEY", OdbcType.Int)
                daMembers.UpdateCommand.Parameters(21).SourceColumn = "ENROLL_KEY"
                daMembers.UpdateCommand.Transaction = daMembers.InsertCommand.Transaction
            End Try
            Try
                daMembers.DeleteCommand = cb.GetDeleteCommand()
            Catch ex As Exception
                daMembers.DeleteCommand = New OdbcCommand("DELETE ENROLL WHERE ENROLL_KEY = ?", MembersConnection)
                daMembers.DeleteCommand.Parameters.Add("@ENROLL_KEY", OdbcType.Int)
                daMembers.DeleteCommand.Parameters(0).Value = "ENROLL_KEY"
                daMembers.DeleteCommand.Transaction = daMembers.InsertCommand.Transaction
            End Try
        Catch ex As Exception
            MsgBox("Error: Unable to access enroll table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select enroll")
        End Try


        'me.combo7.SelectedIndex=ascan(allprov,thisform.gsel2.dataray[1,9],1,-1,2,8)
        If dsMembers.Tables(0).Rows.Count > 0 Then
            Dim I As Integer
            For I = 0 To AllProviders.GetUpperBound(0)
                If dsMembers.Tables(0).Rows(0)(8) = AllProviders(I).ProvKey Then
                    oBillGroups.Combo7.SelectedIndex = I
                End If
            Next
        Else
            oBillGroups.Combo7.SelectedIndex = 0
        End If


    End Sub
    Private Sub LoadArrays()
        Dim oConnection As New OdbcConnection(strconn)
        Dim tq As String
        Dim Kounter As Integer
        Try
            oConnection.Open()
            oCmd = oConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Dim daRays As New OdbcDataAdapter
        Dim dsRays As New DataSet

        If permitted("PROVIDER", "SELECT") Then

            'Load Provider Array
            Dim daProvider As New OdbcDataAdapter
            Dim dsProvider As New DataSet
            tq = "select name, prov_key, providerno from provider"
            Try
                oCmd.CommandText = tq
                daProvider.SelectCommand = oCmd
                daProvider.Fill(dsProvider, "Provider")
            Catch ex As Exception
                MsgBox("Error: Unable to access Provider table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Provider Names")
            End Try
            If dsProvider.Tables("Provider").Rows.Count > 0 Then
                Dim ProviderRows As DataRow
                ReDim AllProviders(dsProvider.Tables("Provider").Rows.Count - 1)
                Kounter = 0
                For Each ProviderRows In dsProvider.Tables("Provider").Rows
                    AllProviders(Kounter).ProvName = ProviderRows("name").ToString.Trim
                    AllProviders(Kounter).ProvKey = ProviderRows("prov_key")
                    AllProviders(Kounter).ProvNo = ProviderRows("providerno")
                    Kounter = Kounter + 1
                Next
            End If
            dsProvider.Clear()
            dsProvider.Dispose()
            dsProvider = Nothing
            daProvider.Dispose()
            daProvider = Nothing

        Else
            allprov(0) = ""
        End If

        Dim pclibrayxml As String
        If "" = m_procodefil Then
            pclibrayxml = addbs(progpath) + "proccodelib.xml"
        Else
            pclibrayxml = m_procodefil
        End If
        If isfile(pclibrayxml) And Not (gbImplementBilling And gbHaveEZClaimServer) Then
            'xmltoarray(filetostr(pclibrayxml), "groupform.productcodes")
            xmltoarray(pclibrayxml, "groupform.productcodes")
        Else
            tq = "SELECT ProcDescription, ProcCode, ProcProductCode, isnull(ProcModifier,'') as ProcModifier, ProcCharge, ProcID  FROM [EZCLAIM BILLING]...[Procedure Code Library] as b ORDER BY b.ProcCode"
            Try
                oCmd.CommandText = tq
                daRays.SelectCommand = oCmd
                daRays.Fill(dsRays, "Rays")
            Catch ex As Exception
                MsgBox("Error: Unable to access [EZCLAIM BILLING]...[Procedure Code Library] " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Load EZclaim Billing Codes")
            End Try
            Dim z As Integer = 0
            If dsRays.Tables("Rays").Rows.Count > 0 Then
                Dim rowRay As DataRow
                ReDim ProductCodes(dsRays.Tables("Rays").Rows.Count - 1)
                For Each rowRay In dsRays.Tables("Rays").Rows
                    ProductCodes(z).ProcDescription = rowRay("ProcDescription").trim
                    ProductCodes(z).ProcCode = rowRay("ProcCode").trim
                    ProductCodes(z).ProcProductCode = rowRay("ProcProductCode").trim
                    ProductCodes(z).ProcModifer = rowRay("ProcModifier").trim
                    ProductCodes(z).ProcCharge = rowRay("ProcCharge")
                    ProductCodes(z).ProcID = rowRay("ProcID")
                    z = z + 1
                Next
            End If
            'thisform.productcodes[z,1]=padr(orays.fields(0).value,50)+" "+padr(orays.fields(1).value,10)+" "+padr(orays.fields(2).value,18)+" "+padr(iif(isnull(orays.fields(3).value),"",orays.fields(3).value),8)+" "+str(orays.fields(4).value,9,2)
        End If

        tq = "select item from piklist where rtrim(fieldd)='BILLING UNIT TYPES'"
        Try
            oCmd.CommandText = tq
            daRays.SelectCommand = oCmd
            daRays.Fill(dsRays, "UnitTypes")
        Catch ex As Exception
            MsgBox("Error: Unable to select from table Piklist for Billing Unit Types " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select from Piklist")
        End Try
        If dsRays.Tables("UnitTypes").Rows.Count > 0 Then
            ReDim UnitTypeRay(dsRays.Tables("UnitTypes").Rows.Count - 1)
            Dim z As Integer = 0
            Dim rowRay As DataRow
            For Each rowRay In dsRays.Tables("UnitTypes").Rows
                UnitTypeRay(z) = rowRay("item").trim
                z = z + 1
            Next
        Else
            ReDim UnitTypeRay(0)
            UnitTypeRay(0) = ""
        End If

        tq = "select item from piklist where rtrim(fieldd)='FUNDING SOURCE'"
        Try
            oCmd.CommandText = tq
            daRays.SelectCommand = oCmd
            daRays.Fill(dsRays, "FundingSource")
        Catch ex As Exception
            MsgBox("Error: Unable to select from table Piklist for Funding Source " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select from Piklist")
        End Try
        If dsRays.Tables("FundingSource").Rows.Count > 0 Then
            ReDim FundSrcRay(dsRays.Tables("FundingSource").Rows.Count - 1)
            Dim z As Integer = 0
            Dim rowRay As DataRow
            For Each rowRay In dsRays.Tables("FundingSource").Rows
                FundSrcRay(z) = rowRay("item").trim
                z = z + 1
            Next
        Else
            ReDim FundSrcRay(0)
            FundSrcRay(0) = ""
        End If

        tq = "select item from piklist where rtrim(fieldd)='BILLING FREQUENCY'"
        Try
            oCmd.CommandText = tq
            daRays.SelectCommand = oCmd
            daRays.Fill(dsRays, "BillFreq")
        Catch ex As Exception
            MsgBox("Error: Unable to select from table Piklist for Billing Frequency " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select from Piklist")
        End Try
        If dsRays.Tables("BillFreq").Rows.Count > 0 Then
            ReDim BillFreqRay(dsRays.Tables("BillFreq").Rows.Count - 1)
            Dim z As Integer = 0
            Dim rowRay As DataRow
            For Each rowRay In dsRays.Tables("BillFreq").Rows
                BillFreqRay(z) = rowRay("item").trim
                z = z + 1
            Next
        Else
            ReDim BillFreqRay(0)
            BillFreqRay(0) = ""
        End If


        tq = "select  item from piklist where upper(fieldd)='ENROLL.PROGTYPE' order by ordr"
        Try
            oCmd.CommandText = tq
            daRays.SelectCommand = oCmd
            daRays.Fill(dsRays, "EnrollProgType")
        Catch ex As Exception
            MsgBox("Error: Unable to select from table Piklist for ENROLL.PROGTYPE " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select from Piklist")
        End Try
        If dsRays.Tables("EnrollProgType").Rows.Count > 0 Then
            ReDim ProgTypeRay(dsRays.Tables("EnrollProgType").Rows.Count - 1)
            Dim z As Integer = 0
            Dim rowRay As DataRow
            For Each rowRay In dsRays.Tables("EnrollProgType").Rows
                ProgTypeRay(z) = rowRay("item").trim
                z = z + 1
            Next
        Else
            ReDim ProgTypeRay(0)
            ProgTypeRay(0) = ""
        End If

        dsRays.Clear()
        dsRays.Dispose()
        dsRays = Nothing
        daRays.Dispose()
        daRays = Nothing
    End Sub
    Public Sub ComboSet()

        With oBillGroups
            .Combo2.SelectedIndex = -1
            .Combo3.SelectedIndex = -1
            .Combo4.SelectedIndex = -1
            .Combo5.SelectedIndex = -1
            .Combo6.SelectedIndex = -1

            Dim row As Integer
            If dsGroup.Tables(0).Rows.Count > 0 Then
                For row = 0 To AllProviders.GetUpperBound(0)
                    If dsGroup.Tables(0).Rows(IIf(.Gsel1.DataGrid.CurrentRowIndex > 0, .Gsel1.DataGrid.CurrentRowIndex, 0))(5) = AllProviders(row).ProvKey Then
                        .Combo1.SelectedIndex = row
                        Exit For
                    End If
                Next
            Else
                .Combo1.SelectedIndex = -1
            End If

            'this.parent.gsel1.dataray[max(1,this.parent.gsel1.list.listindex),9]
            If dsGroup.Tables(0).Rows.Count > 0 Then
                If dsGroup.Tables(0).Rows(IIf(.Gsel1.DataGrid.CurrentRowIndex > 0, .Gsel1.DataGrid.CurrentRowIndex, 0))(8) > "" Then
                    For row = 0 To allStaff.GetUpperBound(0)
                        If dsGroup.Tables(0).Rows(IIf(.Gsel1.DataGrid.CurrentRowIndex > 0, .Gsel1.DataGrid.CurrentRowIndex, 0))(8) = allStaff(row).StaffKey Then
                            .Combo2.SelectedIndex = row
                            Exit For
                        End If
                    Next
                End If
            Else
                .Combo2.SelectedIndex = -1
            End If

            If dsGroup.Tables(0).Rows.Count > 0 Then
                For row = 0 To UnitTypeRay.GetUpperBound(0) 'alen(.UnitTypeRay, 1)
                    'if .dataray[max(1,.list.selectedindex),20]=subs(.unittyperay[z],1,1)
                    If dsGroup.Tables(0).Rows(IIf(.Gsel1.DataGrid.CurrentRowIndex > 0, .Gsel1.DataGrid.CurrentRowIndex, 0))(19) = UnitTypeRay(row).Substring(0, 1) Then
                        .Combo3.SelectedIndex = row
                        Exit For
                    End If
                Next
            End If

            If dsGroup.Tables(0).Rows.Count > 0 Then
                For row = 0 To FundSrcRay.GetUpperBound(0) 'alen(.FundSrcRay, 1)
                    'if .dataray[max(1,.list.selectedindex),22]=subs(.fundsrcray[row],1,1)
                    If dsGroup.Tables(0).Rows(IIf(.Gsel1.DataGrid.CurrentRowIndex > 0, .Gsel1.DataGrid.CurrentRowIndex, 0))(21) = FundSrcRay(row).Substring(0, 1) Then
                        .Combo4.SelectedIndex = row
                        Exit For
                    End If
                Next
            End If

            If dsGroup.Tables(0).Rows.Count > 0 Then
                For row = 0 To BillFreqRay.GetUpperBound(0) 'alen(.BillFreqRay, 1)
                    'if .dataray[max(1,.list.selectedindex),21]=subs(.billfreqray[row],1,1)
                    If dsGroup.Tables(0).Rows(IIf(.Gsel1.DataGrid.CurrentRowIndex > 0, .Gsel1.DataGrid.CurrentRowIndex, 0))(20) = BillFreqRay(row).Substring(0, 1) Then
                        .Combo5.SelectedIndex = row
                        Exit For
                    End If
                Next
            End If

            If dsGroup.Tables(0).Rows.Count > 0 Then
                For row = 0 To ProductCodes.GetUpperBound(0) 'alen(.productcodes, 1)
                    'if .dataray[max(1,.list.selectedindex),23]=.productcodes[row,2] .and. .dataray[max(1,.list.selectedindex),24]=.productcodes[row,3]
                    If dsGroup.Tables(0).Rows(IIf(.Gsel1.DataGrid.CurrentRowIndex > 0, .Gsel1.DataGrid.CurrentRowIndex, 0))(22) = ProductCodes(row).ProcCode And _
                       dsGroup.Tables(0).Rows(IIf(.Gsel1.DataGrid.CurrentRowIndex > 0, .Gsel1.DataGrid.CurrentRowIndex, 0))(23) = ProductCodes(row).ProcProductCode Then
                        .Combo6.SelectedIndex = row
                        Exit For
                    End If
                Next
            End If
        End With 'oBillGroups

    End Sub

    Private Function GetGroupConnection() As OdbcConnection
        Try
            GroupConnection.Open()
            GroupCmd = GroupConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return GroupConnection
    End Function

    Private Function GetMembersConnection() As OdbcConnection
        Try
            MembersConnection.Open()
            MembersCmd = MembersConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return MembersConnection
    End Function
    Private Sub PerformLogicBindings()
        With oBillGroups
            AddHandler .btnOK.Click, AddressOf ActionOn_Ok_Click
            AddHandler .btnCancel.Click, AddressOf ActionOn_Cancel_Click
            AddHandler .GSel1.DataGrid.CurrentCellChanged, AddressOf ActionOn_Gsel1_DataGrid_CurrentCellChanged
            AddHandler .GSel1.gOK.Click, AddressOf ActionOn_Gsel1_Ok_Click
            AddHandler .GSel1.gInsert.Click, AddressOf ActionOn_Gsel1_Insert_Click
            AddHandler .GSel1.gEdit.Click, AddressOf ActionOn_Gsel1_Edit_Click
            AddHandler .GSel1.gCancel.Click, AddressOf ActionOn_Gsel1_Cancel_Click
            AddHandler .GSel1.gDelete.Click, AddressOf ActionOn_Gsel1_Delete_Click
            AddHandler .GSel2.gInsert.Click, AddressOf ActionOn_Gsel2_Insert_Click
            AddHandler .GSel2.gOK.Click, AddressOf ActionOn_Gsel2_OK_Click
            AddHandler .GSel2.gCancel.Click, AddressOf ActionOn_Gsel2_Cancel_Click
            AddHandler .GSel2.gEdit.Click, AddressOf ActionOn_Gsel2_Edit_Click
            AddHandler .GSel2.gDelete.Click, AddressOf ActionOn_Gsel2_Delete_Click
            AddHandler .Combo1.SelectedIndexChanged, AddressOf ActionOn_Combo1_SelectedIndexChanged
            AddHandler .Combo2.SelectedIndexChanged, AddressOf ActionOn_Combo2_SelectedIndexChanged
            AddHandler .Combo3.SelectedIndexChanged, AddressOf ActionOn_Combo3_SelectedIndexChanged
            AddHandler .Combo4.SelectedIndexChanged, AddressOf ActionOn_Combo4_SelectedIndexChanged
            AddHandler .Combo5.SelectedIndexChanged, AddressOf ActionOn_Combo5_SelectedIndexChanged
            AddHandler .Combo6.SelectedIndexChanged, AddressOf ActionOn_Combo6_SelectedIndexChanged
            AddHandler .Combo7.SelectedIndexChanged, AddressOf ActionOn_Combo7_SelectedIndexChanged

        End With 'oBillGroups
    End Sub

    Friend Sub ActionOn_Gsel1_DataGrid_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs)

        With oBillGroups
            .BindingContext(dsGroup.Tables("Group")).EndCurrentEdit()
            daGroup.Update(dsGroup.Tables("Group"))
            'dsGroup.Clear()
            'LoadGroupData()
            dsMembers.Clear()
            LoadMembersData()
            .GSel2.gInsert.Enabled = CanInsertMembers
            .GSel2.gEdit.Enabled = CanEditMembers
            .GSel2.gDelete.Enabled = CanDeleteMembers
        End With 'ActionOnDataGrid1_CurrentCellChanged

        ComboSet()

    End Sub 'ActionOnDataGrid1_CurrentCellChanged

    Friend Sub ActionOn_Ok_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)
        Try
            With oBillGroups
                ' commit Membersations
                .BindingContext(dsMembers.Tables("Members")).EndCurrentEdit()
                MembersTrans.Commit()
                MembersTransCommitted = True
                dsMembers.Tables("Members").Rows(.GSel2.DataGrid.CurrentRowIndex).AcceptChanges()
                dropconn(MembersConnection)
                ' commit Group
                .BindingContext(dsGroup.Tables("Group")).EndCurrentEdit()
                GroupTrans.Commit()
                GroupTransCommitted = True
                dsGroup.Tables("Group").Rows(.GSel1.DataGrid.CurrentRowIndex).AcceptChanges()
                dropconn(GroupConnection)
            End With 'oBillGroups
        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        dsGroup.Clear()
        dsGroup.Dispose()
        dsGroup = Nothing
        daGroup.Dispose()
        daGroup = Nothing
        dsMembers.Clear()
        dsMembers.Dispose()
        dsMembers = Nothing
        daMembers.Dispose()
        daMembers = Nothing

    End Sub 'ActionOnOkClick

    Friend Sub ActionOn_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        GroupTrans.Rollback()
        MembersTrans.Rollback()
        dsGroup.Clear()
        dsGroup.Dispose()
        dsGroup = Nothing
        daGroup.Dispose()
        daGroup = Nothing
        dsMembers.Clear()
        dsMembers.Dispose()
        dsMembers = Nothing
        daMembers.Dispose()
        daMembers = Nothing

    End Sub 'ActionOnCancelClick
    Friend Sub ActionOn_Gsel1_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBillGroups
            .GSel1.DataGrid.ReadOnly = False
            inedit = 0
            ' 0. title, 
            ' 1. subtitle, 
            ' 2. progloc, 
            ' 3. start, 
            ' 4. endd, 
            ' 5. group_attend.prov_key, 
            ' 6. resp_key, 
            ' 7. isnull(provider.name,'') as provname, 
            ' 8. isnull(rtrim(staff.llast)+', '+staff.ffirst,'') as stafname, 
            ' 9. case when group_attend.prov_key>0 then provider.providerno else staff.bilprovrid end as providercode, 
            '10. ru, 
            '11. reascomp, 
            '12. status, 
            '13. enroltype, 
            '14. group_attend.notes, 
            '15. bilapproved, 
            '16. bildollaralloc, 
            '17. bildollarapprvd, 
            '18. bilunitcost, 
            '19. bilunitmsur, 
            '20. bilfreq, 
            '21. bilfundsrc, 
            '22. bilprocedu,
            '23. bilproduct, 
            '24. bilprocmodi, 
            '25. bilprockey, 
            '26. groupat_key 
            Try
                .BindingContext(dsGroup.Tables("Group")).EndCurrentEdit()
                .BindingContext(dsGroup.Tables("Group")).Position = .BindingContext(dsGroup.Tables("Group")).Count - 1
                .BindingContext(dsGroup.Tables("Group")).AddNew()
                .BindingContext(dsGroup.Tables("Group")).Position = .BindingContext(dsGroup.Tables("Group")).Count - 1
                dsGroup.Tables("Group").Rows(.BindingContext(dsGroup.Tables("Group")).Position)(0) = "" ' 0. title, 
                dsGroup.Tables("Group").Rows(.BindingContext(dsGroup.Tables("Group")).Position)(1) = "" ' 1. subtitle,
                dsGroup.Tables("Group").Rows(.BindingContext(dsGroup.Tables("Group")).Position)(2) = "" ' 2. progloc,
                dsGroup.Tables("Group").Rows(.BindingContext(dsGroup.Tables("Group")).Position)(3) = Now ' 3. start,
                dsGroup.Tables("Group").Rows(.BindingContext(dsGroup.Tables("Group")).Position)(4) = DateAdd(DateInterval.Year, 1, Now) ' 4. endd,
                dsGroup.Tables("Group").Rows(.BindingContext(dsGroup.Tables("Group")).Position)(5) = 0 ' 5. group_attend.prov_key,
                dsGroup.Tables("Group").Rows(.BindingContext(dsGroup.Tables("Group")).Position)(6) = 0 ' 6. resp_key,
                dsGroup.Tables("Group").Rows(.BindingContext(dsGroup.Tables("Group")).Position)(7) = "" ' 7. isnull(provider.name,'') as provname,
                dsGroup.Tables("Group").Rows(.BindingContext(dsGroup.Tables("Group")).Position)(8) = "" ' 8. isnull(rtrim(staff.llast)+', '+staff.ffirst,'') as stafname,
                dsGroup.Tables("Group").Rows(.BindingContext(dsGroup.Tables("Group")).Position)(9) = "" ' 9. case when group_attend.prov_key>0 then provider.providerno else staff.bilprovrid end as providercode,
                dsGroup.Tables("Group").Rows(.BindingContext(dsGroup.Tables("Group")).Position)(10) = "" '10. ru,
                dsGroup.Tables("Group").Rows(.BindingContext(dsGroup.Tables("Group")).Position)(11) = "" '11. reascomp,
                dsGroup.Tables("Group").Rows(.BindingContext(dsGroup.Tables("Group")).Position)(12) = "" '12. status, 
                dsGroup.Tables("Group").Rows(.BindingContext(dsGroup.Tables("Group")).Position)(13) = "" '13. enroltype,
                dsGroup.Tables("Group").Rows(.BindingContext(dsGroup.Tables("Group")).Position)(14) = "" '14. group_attend.notes,
                dsGroup.Tables("Group").Rows(.BindingContext(dsGroup.Tables("Group")).Position)(15) = True '15. bilapproved,
                dsGroup.Tables("Group").Rows(.BindingContext(dsGroup.Tables("Group")).Position)(16) = 0 '16. bildollaralloc,
                dsGroup.Tables("Group").Rows(.BindingContext(dsGroup.Tables("Group")).Position)(17) = 0 '17. bildollarapprvd,
                dsGroup.Tables("Group").Rows(.BindingContext(dsGroup.Tables("Group")).Position)(18) = 0 '18. bilunitcost,
                dsGroup.Tables("Group").Rows(.BindingContext(dsGroup.Tables("Group")).Position)(19) = "" '19. bilunitmsur,
                dsGroup.Tables("Group").Rows(.BindingContext(dsGroup.Tables("Group")).Position)(20) = "" '20. bilfreq,
                dsGroup.Tables("Group").Rows(.BindingContext(dsGroup.Tables("Group")).Position)(21) = "" '21. bilfundsrc,
                dsGroup.Tables("Group").Rows(.BindingContext(dsGroup.Tables("Group")).Position)(22) = "" '22. bilprocedu,
                dsGroup.Tables("Group").Rows(.BindingContext(dsGroup.Tables("Group")).Position)(23) = "" '23. bilproduct,
                dsGroup.Tables("Group").Rows(.BindingContext(dsGroup.Tables("Group")).Position)(24) = "" '24. bilprocmodi,
                dsGroup.Tables("Group").Rows(.BindingContext(dsGroup.Tables("Group")).Position)(25) = 0 '25. bilprockey,
                dsGroup.Tables("Group").Rows(.BindingContext(dsGroup.Tables("Group")).Position)(26) = -1 '26. groupat_key 
                .GSel1.DataGrid.Refresh()
                .GSel1.DataGrid.CurrentRowIndex = .BindingContext(dsGroup.Tables("Group")).Count - 1
                .Refresh()
                dsGroup.Tables("Group").Rows(.GSel1.DataGrid.CurrentRowIndex)(26) = GetaKey("Group_Attend")
            Catch ex As Exception

            End Try
            EnablerG1(True)
            .GSel1.DataGrid.ReadOnly = False
            .GSel1.DataGrid.AllowNavigation = False
            .GSel1.DataGrid.Enabled = True
            .GSel1.gDelete.Visible = False
            .GSel1.gInsert.Visible = False
            .GSel1.gEdit.Visible = False
            .GSel1.gOK.Visible = True
            .GSel1.gCancel.Visible = True
            LoadMembersData()
            .GSel2.gInsert.Enabled = False
            .GSel2.gEdit.Enabled = False
            .GSel2.gDelete.Enabled = False
        End With 'oBillGroups

    End Sub 'ActionOn_g1Insert_Click

    Friend Sub ActionOn_Gsel1_Ok_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBillGroups
            If "" <> dsGroup.Tables("Group").Rows(.GSel1.DataGrid.CurrentRowIndex)(0).trim Then 'And "" <> dsGroup.Tables("Group").Rows(.Gsel1.DataGrid.CurrentRowIndex)(1).trim Then
                dsGroup.Tables("Group").Rows(.GSel1.DataGrid.CurrentRowIndex).EndEdit()
                daGroup.Update(dsGroup.Tables("Group"))
                .GSel1.gDelete.Visible = True 'permitted("Group", "Delete")
                .GSel1.gInsert.Visible = True 'permitted("Group", "Insert")
                .GSel1.gEdit.Visible = True 'permitted("Group", "Update")
                .GSel1.gOK.Visible = False
                .GSel1.gCancel.Visible = False
                inedit = 1
                .GSel2.gInsert.Enabled = dsGroup.Tables(0).Rows.Count > 0 And CanInsertMembers
                .GSel2.gEdit.Enabled = dsMembers.Tables(0).Rows.Count > 0 And CanEditMembers
                .GSel2.gDelete.Enabled = dsMembers.Tables(0).Rows.Count > 0 And CanDeleteMembers
            Else
                Dim usersaid As MsgBoxResult
                usersaid = MsgBox("The Group number field must be filled out" + Chr(13) + "in order to insert this record into the database." + Chr(13) + "Click OK to try again." + Chr(13) + "Click Cancel to abandon.", MsgBoxStyle.Exclamation + MsgBoxStyle.OkCancel)
                If usersaid = vbCancel Then
                    ActionOn_Gsel1_Cancel_Click(sender, e)
                End If
            End If
            EnablerG1(False)
            .GSel1.DataGrid.ReadOnly = True
            .GSel1.DataGrid.AllowNavigation = True
            .GSel1.DataGrid.Enabled = True
            .GSel2.DataGrid.ReadOnly = True
            .GSel2.DataGrid.AllowNavigation = True
            .GSel2.DataGrid.Enabled = True
            .GSel2.gOK.Visible = False
            .GSel2.gCancel.Visible = False
            .GSel2.gInsert.Visible = True
            .GSel2.gEdit.Visible = True
            .GSel2.gDelete.Visible = False
        End With 'oBillGroups

    End Sub 'ActionOn_g1Ok_Click

    Friend Sub ActionOn_Gsel1_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBillGroups
            EnablerG1(True)
            dsGroup.Tables("Group").Rows(.GSel1.DataGrid.CurrentRowIndex).BeginEdit()
            .GSel1.DataGrid.ReadOnly = False
            .GSel1.DataGrid.AllowNavigation = False
            .GSel1.DataGrid.Enabled = True
            .GSel2.DataGrid.Enabled = False
            .GSel1.gDelete.Visible = False
            .GSel1.gInsert.Visible = False
            .GSel1.gEdit.Visible = False
            .GSel1.gOK.Visible = True
            .GSel1.gCancel.Visible = True
            .GSel2.gInsert.Enabled = False
            .GSel2.gEdit.Enabled = False
            .GSel2.gDelete.Enabled = False
            inedit = 1
        End With 'oBillGroups

    End Sub 'ActionOn_g1Edit_Click

    Friend Sub ActionOn_Gsel1_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBillGroups
            .BindingContext(dsGroup.Tables("Group")).CancelCurrentEdit()
            dsGroup.Tables("Group").Rows(.GSel1.DataGrid.CurrentRowIndex).RejectChanges()
            If inedit Then
                dsGroup.Tables("Group").Rows(.GSel1.DataGrid.CurrentRowIndex).CancelEdit()
            Else
                If .GSel1.DataGrid.CurrentRowIndex >= 0 Then
                    .BindingContext(dsGroup.Tables("Group")).RemoveAt(.GSel1.DataGrid.CurrentRowIndex)
                End If
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel1.DataGrid.DataSource, .GSel1.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel1.DataGrid.Refresh()
            .GSel1.gDelete.Visible = True
            .GSel1.gInsert.Visible = True
            .GSel1.gEdit.Visible = True
            .GSel1.gOK.Visible = False
            .GSel1.gCancel.Visible = False
            .GSel2.gInsert.Enabled = dsGroup.Tables(0).Rows.Count > 0 And CanInsertMembers
            .GSel2.gEdit.Enabled = dsMembers.Tables(0).Rows.Count > 0 And CanEditMembers
            .GSel2.gDelete.Enabled = dsMembers.Tables(0).Rows.Count > 0 And CanDeleteMembers
            inedit = 0
            EnablerG1(False)
            .GSel1.DataGrid.ReadOnly = True
            .GSel1.DataGrid.AllowNavigation = True
            .GSel1.DataGrid.Enabled = True
            .GSel2.DataGrid.ReadOnly = True
            .GSel2.DataGrid.AllowNavigation = True
            .GSel2.DataGrid.Enabled = True
        End With 'oBillGroups

    End Sub 'ActionOn_g1Cancel_Click

    Friend Sub ActionOn_Gsel1_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        oBillGroups.BindingContext(dsGroup.Tables("Group")).RemoveAt(oBillGroups.GSel1.DataGrid.CurrentRowIndex)

    End Sub 'ActionOn_g1Delete_Click
    Friend Sub ActionOn_Gsel2_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        inedit = 0
        ' 0. rtrim(clients.lname)+', '+rtrim(rtrim(clients.fname)+' '+clients.mname) as clifullname, 
        ' 1. start, 
        ' 2. endd, 
        ' 3. str(bildollaralloc,9,2) as bildollaralloc, 
        ' 4. isnull((SELECT TOP 1 OBJNO FROM SERVOBJ WHERE SERVOBJ.ENROLL_KEY=ENROLL.ENROLL_KEY ),'      ') AS SERVOBJNO, 
        ' 5. enroll.client_key, 
        ' 6. title, 
        ' 7. progloc, 
        ' 8. prov_key, 
        ' 9. enroll.resp_key, 
        '10. ru, 
        '11. status, 
        '12. enroltype, 
        '13. bildollarapprvd, 
        '14. bilunitcost, 
        '15. bilunitmsur, 
        '16. bilfreq, 
        '17. bilfundsrc, 
        '18. bilprocedu, 
        '19. bilproduct, 
        '20. bilapproved, 
        '21. bilprocmodi, 
        '22. subtitle, 
        '23. enroll_key from enroll 
        With oBillGroups
            Try
                .BindingContext(dsMembers.Tables("Members")).EndCurrentEdit()
                .BindingContext(dsMembers.Tables("Members")).Position = .BindingContext(dsMembers.Tables("Members")).Count - 1
                .BindingContext(dsMembers.Tables("Members")).AddNew()
                .BindingContext(dsMembers.Tables("Members")).Position = .BindingContext(dsMembers.Tables("Members")).Count - 1
                Dim NewRowDex As Integer = .BindingContext(dsMembers.Tables("Members")).Position
                dsMembers.Tables(0).Rows(NewRowDex)(0) = "" ' 0. rtrim(clients.lname)+', '+rtrim(rtrim(clients.fname)+' '+clients.mname) as clifullname, 
                dsMembers.Tables(0).Rows(NewRowDex)(1) = Now ' 1. start, 
                dsMembers.Tables(0).Rows(NewRowDex)(2) = DateAdd(DateInterval.Year, 1, Now) ' 2. endd, 
                dsMembers.Tables(0).Rows(NewRowDex)(3) = "" ' 3. str(bildollaralloc,9,2) as bildollaralloc, 
                dsMembers.Tables(0).Rows(NewRowDex)(4) = "" ' 4. isnull((SELECT TOP 1 OBJNO FROM SERVOBJ WHERE SERVOBJ.ENROLL_KEY=ENROLL.ENROLL_KEY ),'      ') AS SERVOBJNO, 
                dsMembers.Tables(0).Rows(NewRowDex)(5) = "" ' 5. enroll.client_key, 
                dsMembers.Tables(0).Rows(NewRowDex)(6) = "" ' 6. title, 
                dsMembers.Tables(0).Rows(NewRowDex)(7) = "" ' 7. progloc, 
                dsMembers.Tables(0).Rows(NewRowDex)(8) = 0 ' 8. prov_key, 
                dsMembers.Tables(0).Rows(NewRowDex)(9) = 0 ' 9. enroll.resp_key, 
                dsMembers.Tables(0).Rows(NewRowDex)(10) = "" '10. ru, 
                dsMembers.Tables(0).Rows(NewRowDex)(11) = "" '11. status, 
                dsMembers.Tables(0).Rows(NewRowDex)(12) = "" '12. enroltype, 
                dsMembers.Tables(0).Rows(NewRowDex)(13) = 0 '13. bildollarapprvd, 
                dsMembers.Tables(0).Rows(NewRowDex)(14) = 0 '14. bilunitcost, 
                dsMembers.Tables(0).Rows(NewRowDex)(15) = "" '15. bilunitmsur, 
                dsMembers.Tables(0).Rows(NewRowDex)(16) = "" '16. bilfreq, 
                dsMembers.Tables(0).Rows(NewRowDex)(17) = "" '17. bilfundsrc, 
                dsMembers.Tables(0).Rows(NewRowDex)(18) = "" '18. bilprocedu, 
                dsMembers.Tables(0).Rows(NewRowDex)(19) = "" '19. bilproduct, 
                dsMembers.Tables(0).Rows(NewRowDex)(20) = "" '20. bilapproved, 
                dsMembers.Tables(0).Rows(NewRowDex)(21) = "" '21. bilprocmodi, 
                dsMembers.Tables(0).Rows(NewRowDex)(22) = "" '22. subtitle, 
                dsMembers.Tables(0).Rows(NewRowDex)(23) = -1 '23. enroll_key from enroll 
                .GSel2.DataGrid.Refresh()
                .GSel2.DataGrid.CurrentRowIndex = .BindingContext(dsMembers.Tables("Members")).Count - 1
                .Refresh()
                dsMembers.Tables("Members").Rows(.GSel2.DataGrid.CurrentRowIndex)(11) = GetaKey("enroll")
            Catch ex As Exception

            End Try
            .GSel2.gDelete.Visible = False
            .GSel2.gInsert.Visible = False
            .GSel2.gEdit.Visible = False
            .GSel2.gOK.Visible = True
            .GSel2.gCancel.Visible = True
            .GSel1.gInsert.Enabled = False
            .GSel1.gEdit.Enabled = False
            .GSel1.gDelete.Enabled = False
            EnablerG2(True)
            .GSel2.DataGrid.ReadOnly = False
            .GSel2.DataGrid.AllowNavigation = False
            .GSel2.DataGrid.Enabled = True
            .GSel1.DataGrid.ReadOnly = True
            .GSel1.DataGrid.AllowNavigation = False
            .GSel1.DataGrid.Enabled = False
        End With 'oBillGroups

    End Sub 'ActionOn_g2Insert_Click

    Friend Sub ActionOn_Gsel2_OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBillGroups
            If "" <> dsMembers.Tables("Members").Rows(.GSel2.DataGrid.CurrentRowIndex)(0).trim And "" <> dsMembers.Tables("Members").Rows(.GSel2.DataGrid.CurrentRowIndex)(1).trim Then
                dsMembers.Tables("Members").Rows(.GSel2.DataGrid.CurrentRowIndex).EndEdit()
                daMembers.Update(dsMembers.Tables("Members"))
                .GSel2.gDelete.Visible = False
                .GSel2.gInsert.Visible = False
                .GSel2.gEdit.Visible = False
                .GSel2.gOK.Visible = True
                .GSel2.gCancel.Visible = True
                .GSel1.gInsert.Enabled = CanInsertGroups
                .GSel1.gEdit.Enabled = CanEditGroups
                .GSel1.gDelete.Enabled = CanDeleteGroups
                inedit = 1
            Else
                Dim usersaid As MsgBoxResult
                usersaid = MsgBox("We cannot enter a blank record into the database." + Chr(13) + "Click OK to try again." + Chr(13) + "Click Cancel to abandon.", MsgBoxStyle.Exclamation + MsgBoxStyle.OkCancel)
                If usersaid = 2 Then
                    ActionOn_Gsel2_Cancel_Click(sender, e)
                End If
            End If
            EnablerG2(False)
            .GSel1.DataGrid.ReadOnly = True
            .GSel1.DataGrid.AllowNavigation = True
            .GSel1.DataGrid.Enabled = True
            .GSel2.DataGrid.ReadOnly = True
            .GSel2.DataGrid.AllowNavigation = True
            .GSel2.DataGrid.Enabled = True
            .GSel2.gOK.Visible = False
            .GSel2.gCancel.Visible = False
            .GSel2.gInsert.Visible = True
            .GSel2.gEdit.Visible = True
            .GSel2.gDelete.Visible = False
        End With 'oBillGroups

    End Sub 'ActionOn_g2OK_Click

    Friend Sub ActionOn_Gsel2_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBillGroups
            .BindingContext(dsMembers.Tables("Members")).CancelCurrentEdit()
            dsMembers.Tables("Members").Rows(.GSel2.DataGrid.CurrentRowIndex).RejectChanges()
            If inedit Then
                dsMembers.Tables("Members").Rows(.GSel2.DataGrid.CurrentRowIndex).CancelEdit()
            Else
                .BindingContext(dsMembers.Tables("Members")).RemoveAt(.GSel2.DataGrid.CurrentRowIndex)
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel2.DataGrid.DataSource, .GSel2.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel2.DataGrid.Refresh()
            .GSel2.gDelete.Visible = True 'permitted("Membersations", "Delete")
            .GSel2.gInsert.Visible = True 'permitted("Membersations", "Insert")
            .GSel2.gEdit.Visible = True 'permitted("Membersations", "Update")
            .GSel2.gOK.Visible = False
            .GSel2.gCancel.Visible = False
            .GSel1.gInsert.Enabled = CanInsertGroups
            .GSel1.gEdit.Enabled = CanEditGroups
            .GSel1.gDelete.Enabled = CanDeleteGroups
            inedit = 0
            EnablerG2(False)
            .GSel1.DataGrid.ReadOnly = True
            .GSel1.DataGrid.AllowNavigation = True
            .GSel1.DataGrid.Enabled = True
            .GSel2.DataGrid.ReadOnly = True
            .GSel2.DataGrid.AllowNavigation = True
            .GSel2.DataGrid.Enabled = True
        End With 'oBillGroups

    End Sub 'ActionOn_g2Cancel_Click

    Friend Sub ActionOn_Gsel2_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBillGroups
            'stashcurrentrow()
            dsMembers.Tables("Members").Rows(.GSel2.DataGrid.CurrentRowIndex).BeginEdit()
            .GSel2.gDelete.Visible = False 'permitted("Membersations", "Delete")
            .GSel2.gInsert.Visible = False 'permitted("Membersations", "Insert")
            .GSel2.gEdit.Visible = False 'permitted("Membersations", "Update")
            .GSel2.gOK.Visible = True
            .GSel2.gCancel.Visible = True
            .GSel1.gInsert.Enabled = False
            .GSel1.gEdit.Enabled = False
            .GSel1.gDelete.Enabled = False
            inedit = 1
            EnablerG2(True)
            .GSel2.DataGrid.ReadOnly = False
            .GSel2.DataGrid.AllowNavigation = False
            .GSel2.DataGrid.Enabled = True
            .GSel2.DataGrid.ReadOnly = True
            .GSel2.DataGrid.AllowNavigation = False
            .GSel1.DataGrid.Enabled = False
        End With 'oBillGroups

    End Sub 'ActionOn_g2Edit_Click

    Friend Sub ActionOn_Gsel2_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        oBillGroups.BindingContext(dsMembers.Tables("Members")).RemoveAt(oBillGroups.GSel2.DataGrid.CurrentRowIndex)

    End Sub 'ActionOn_g2Delete_Click

    Private Sub EnablerG1(ByVal param As Boolean)
        Dim ctrl As Control
        Dim childCtrl As Control
        With oBillGroups
            .Check1.Enabled = param
            .Combo1.Enabled = param
            .Combo2.Enabled = param
            .Combo3.Enabled = param
            .Combo4.Enabled = param
            .Combo5.Enabled = param
            .Combo6.Enabled = param
            .progtype_Combo.Enabled = param
            .Text5.Enabled = param
            .Gsel1.DataGrid.ReadOnly = Not param
            .Gsel1.DataGrid.AllowNavigation = Not param
            For Each ctrl In .Gsel1.DataGrid.Controls
                ctrl.Enabled = param
                If ctrl.HasChildren Then
                    For Each childCtrl In ctrl.Controls
                        childCtrl.Enabled = param
                    Next
                End If
                ctrl.BackColor = ActiveBackColor
                ctrl.ForeColor = ActiveForeColor
            Next
        End With
    End Sub 'oBillGroups
    Private Sub EnablerG2(ByVal param As Boolean)
        Dim ctrl As Control
        Dim childCtrl As Control
        With oBillGroups
            .Combo7.Enabled = param
            .Gsel2.DataGrid.ReadOnly = Not param
            .Gsel2.DataGrid.AllowNavigation = Not param
            For Each ctrl In .Gsel2.DataGrid.Controls
                ctrl.Enabled = param
                If ctrl.HasChildren Then
                    For Each childCtrl In ctrl.Controls
                        childCtrl.Enabled = param
                    Next
                End If
                ctrl.BackColor = ActiveBackColor
                ctrl.ForeColor = ActiveForeColor
            Next
        End With 'oBillGroups
    End Sub

    Friend Sub ActionOn_Combo1_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        If Not LoadingForm Then
            If dsGroup.Tables(0).Rows.Count > 0 Then
                With oBillGroups
                    dsGroup.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(5) = AllProviders(.Combo1.SelectedIndex).ProvKey
                    If dsGroup.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(5) > 0 Then
                        .Text1.Text = AllProviders(.Combo1.SelectedIndex).ProvNo
                    End If
                End With 'oBillGroups
            End If
        End If

    End Sub 'ActionOnCombo1_SelectedIndexChanged

    Friend Sub ActionOn_Combo2_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        If Not LoadingForm Then
            If dsGroup.Tables(0).Rows.Count > 0 Then
                With oBillGroups
                    dsGroup.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(6) = allStaff(.Combo2.SelectedIndex).StaffKey
                    If dsGroup.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(5) = 0 And permitted("STAFF", "SELECT") Then
                        Dim oConnection As New OdbcConnection(strconn)
                        Dim tq As String
                        Dim Kounter As Integer
                        Try
                            oConnection.Open()
                            oCmd = oConnection.CreateCommand
                        Catch ex As Exception
                            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
                        End Try
                        tq = "SELECT BILPROVRID FROM STAFF WHERE STAFF_KEY=" + dsGroup.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(6).ToString.Trim 'ltrim(str(this.parent.gsel1.dataray[max(1,this.parent.gsel1.list.listindex),7])))
                        Dim daStafProv As New OdbcDataAdapter
                        Dim dsStafProv As New DataSet
                        Try
                            oCmd.CommandText = tq
                            daStafProv.SelectCommand = oCmd
                            daStafProv.Fill(dsStafProv, "StafProv")
                        Catch ex As Exception
                            MsgBox("Error: Unable to access Staff table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Provider Names from Staff")
                        End Try
                        If dsStafProv.Tables(0).Rows.Count > 0 Then
                            Dim rowStafProv As DataRow
                            For Each rowStafProv In dsStafProv.Tables(0).Rows
                                .Text1.Text = rowStafProv("bilprovrid").trim
                            Next
                        End If 'dsStafProv.Tables(0).Rows.Count > 0
                        dsStafProv.Clear()
                        dsStafProv.Dispose()
                        dsStafProv = Nothing
                        daStafProv.Dispose()
                        daStafProv = Nothing
                    End If 'dsGroup.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(5) = 0 And permitted("STAFF", "SELECT") 
                End With 'oBillGroups
            End If 'dsGroup.Tables(0).Rows.Count > 0 
        End If 'Not LoadingForm 

    End Sub 'ActionOnCombo2_SelectedIndexChanged

    Friend Sub ActionOn_Combo3_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        If Not LoadingForm Then
            If dsGroup.Tables(0).Rows.Count > 0 Then
                dsGroup.Tables(0).Rows(oBillGroups.GSel1.DataGrid.CurrentRowIndex)(19) = _
                    UnitTypeRay(oBillGroups.Combo3.SelectedIndex).Substring(0, 1)
            End If 'dsGroup.Tables(0).Rows.Count > 0
        End If 'Not LoadingForm 

    End Sub 'ActionOnCombo3_SelectedIndexChanged

    Friend Sub ActionOn_Combo6_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        If Not LoadingForm Then
            If dsGroup.Tables(0).Rows.Count > 0 Then
                With oBillGroups
                    'thisform.gsel1.dataray[max(1,thisform.gsel1.list.listindex),23]=thisform.productcodes[this.ListIndex,2]
                    'thisform.gsel1.dataray[max(1,thisform.gsel1.list.listindex),24]=thisform.productcodes[this.ListIndex,3]
                    'thisform.gsel1.dataray[max(1,thisform.gsel1.list.listindex),25]=thisform.productcodes[this.ListIndex,4]
                    'thisform.gsel1.dataray[max(1,thisform.gsel1.list.listindex),19]=VAL(thisform.productcodes[this.ListIndex,5])
                    'thisform.gsel1.dataray[max(1,thisform.gsel1.list.listindex),26]=thisform.productcodes[this.ListIndex,6]
                    dsGroup.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(22) = ProductCodes(.Combo6.SelectedIndex).ProcCode
                    dsGroup.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(23) = ProductCodes(.Combo6.SelectedIndex).ProcProductCode
                    dsGroup.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(24) = ProductCodes(.Combo6.SelectedIndex).ProcModifer
                    dsGroup.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(18) = ProductCodes(.Combo6.SelectedIndex).ProcCharge
                    dsGroup.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(25) = ProductCodes(.Combo6.SelectedIndex).ProcID
                End With 'oBillGroups
            End If 'dsGroup.Tables(0).Rows.Count
        End If 'Not LoadingForm

    End Sub 'ActionOnCombo6_SelectedIndexChanged

    'Private Sub progtype_Combo_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles progtype_Combo.SelectedIndexChanged
    '    dsGroup.Tables(0).Rows(Me.Gsel1.DataGrid.CurrentRowIndex)(12) = ProgTypeRay(Me.progtype_Combo.SelectedIndex)
    'End Sub

    Friend Sub ActionOn_Combo4_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        If Not LoadingForm Then
            If dsGroup.Tables(0).Rows.Count > 0 Then
                'thisform.gsel1.dataray[max(1,thisform.gsel1.list.listindex),22]=subs(this.Value,1,1)
                dsGroup.Tables(0).Rows(oBillGroups.GSel1.DataGrid.CurrentRowIndex)(21) = _
                    FundSrcRay(oBillGroups.Combo4.SelectedIndex).Substring(0, 1)
            End If 'dsGroup.Tables(0).Rows.Count > 0
        End If 'Not LoadingForm 

    End Sub 'ActionOnCombo4_SelectedIndexChanged

    Friend Sub ActionOn_Combo5_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        If Not LoadingForm Then
            If dsGroup.Tables(0).Rows.Count > 0 Then
                'thisform.gsel1.dataray[max(1,thisform.gsel1.list.listindex),21]=subs(this.Value,1,1)
                dsGroup.Tables(0).Rows(oBillGroups.GSel1.DataGrid.CurrentRowIndex)(20) = _
                    BillFreqRay(oBillGroups.Combo5.SelectedIndex).Substring(0, 1)
            End If 'dsGroup.Tables(0).Rows.Count > 0
        End If 'Not LoadingForm 

    End Sub 'ActionOnCombo5_SelectedIndexChanged

    Friend Sub ActionOn_Combo7_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        If Not LoadingForm Then
            If dsGroup.Tables(0).Rows.Count > 0 Then
                'this.parent.gsel2.dataray[max(1,this.parent.gsel2.list.listindex),9]=allprov[this.ListIndex,2]
                'if this.parent.gsel2.dataray[max(1,this.parent.gsel2.list.listindex),9]>0
                '     thisform.text2.Value=allprov[this.ListIndex,3]
                'End If
                With oBillGroups
                    dsGroup.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(8) = AllProviders(.Combo7.SelectedIndex).ProvKey
                    If dsGroup.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(8) > 0 Then
                        .Text2.Text = AllProviders(.Combo7.SelectedIndex).ProvNo
                    End If 'dsGroup.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(8) > 0 
                End With 'oBillGroups
            End If 'dsGroup.Tables(0).Rows.Count > 0
        End If 'Not LoadingForm 

    End Sub 'ActionOnCombo7_SelectedIndexChanged

End Class
