Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection

Public Class cusBehaviorCensus

    Friend WithEvents oMainForm As PPSDotNet.Form1
    Private oCensus As cntCensus

    Friend Structure struLivUnits
        Friend Location As String
        Friend LivUnitKey As Integer
        Friend External As Boolean
    End Structure
    Friend AllLivUnit(0) As struLivUnits


    'Data Adapters
    Friend da_liv_unit As New OdbcDataAdapter
    Friend da_Stays As New OdbcDataAdapter
    Friend da_Stays2 As New OdbcDataAdapter
    Friend da_Census As New OdbcDataAdapter
    Friend da_StaysCalc As New OdbcDataAdapter

    'Data Sets
    Friend ds_liv_unit As New DataSet
    Friend ds_Stays As New DataSet
    Friend ds_Stays2 As New DataSet
    Friend ds_Census As New DataSet
    Friend ds_StaysCalc As New DataSet

    'Connections
    Private liv_unit_Connection As New OdbcConnection(strconn)
    Private Stays_Connection As New OdbcConnection(strconn)
    Private Stays2_Connection As New OdbcConnection(strconn)
    Private Census_Connection As New OdbcConnection(strconn)
    Private StaysCalc_Connection As New OdbcConnection(strconn)

    'ODBC Commands
    Private liv_unit_Cmd As OdbcCommand
    Private Stays_Cmd As OdbcCommand
    Private Stays2_Cmd As OdbcCommand
    Private Census_Cmd As OdbcCommand
    Private StaysCalc_Cmd As OdbcCommand

    'ODBC Transactions
    Private liv_unit_Trans As OdbcTransaction
    Private Stays_Trans As OdbcTransaction
    Private Stays2_Trans As OdbcTransaction
    Private Census_Trans As OdbcTransaction
    Private StaysCalc_Trans As OdbcTransaction

    'Transaction Flags
    Friend liv_unit_TransCommitted As Boolean
    Friend Stays_TransCommitted As Boolean
    Friend Stays2_TransCommitted As Boolean
    Friend Census_TransCommitted As Boolean
    Friend StaysCalc_TransCommitted As Boolean

    Friend heldkey As Integer

    Private FirstTime As Boolean = True


    Friend Sub ActionOnCensus_Load(ByRef oCtrl As cntCensus, ByRef oForm As PPSDotNet.Form1)

        oCensus = oCtrl
        oMainForm = oForm

        ' Bind the various container controls 
        ' to procedures of this class
        '------------------------------------
        PerformLogicBindings()

        If FirstTime Then
            SetInitialTransactionState()
            Load_Arrays()
            Load_liv_unit_Data()
            Load_Stays_Data()
            Load_Stays2_Data()
            Load_Census_Data()
            FormatContainer()
        Else
            StartLivUnitTransaction()
            StartStaysTransaction()
            StartStays2Transaction()
            StartCensusTransaction()
        End If


    End Sub 'ActionOnCensus_Load
    Private Sub FormatContainer()
        With oCensus
            .Visible = False
            .btnSpellChkr.Enabled = False


            Dim z As Integer
            For z = 0 To AllLivUnit.GetUpperBound(0)
                .ComboBox1.Items.Add(AllLivUnit(z).Location)
            Next
            For z = 0 To allClient.GetUpperBound(0)
                .ComboBox2.Items.Add(allClient(z).clifull)
            Next


            .Gsel1.DataGrid.DataSource = ds_liv_unit
            .Gsel1.DataGrid.DataMember = "liv_unit"

            Dim ts1 As New DataGridTableStyle
            ts1.MappingName = "liv_unit"
            Dim myDataCol1 As New DataGridTextBoxColumn

            FormatGsel("liv_unit", .GSel1)

            '0. location,

            With ts1.GridColumnStyles
                ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(0)
                    .HeaderText = "Location"
                    .MappingName = "location"
                    .Width = 0.95 * oCensus.Gsel1.DataGrid.Width '50 '.Gsel1.DataGrid.Width
                    .NullText = String.Empty
                End With

                ts1.GridColumnStyles.Add(myDataCol1)
                oCensus.Gsel1.DataGrid.TableStyles.Add(ts1)
            End With
            .Gsel1.DataGrid.CaptionVisible = False
            '.Gsel1.DataGrid.CaptionText = "Location"

            .Gsel1.gInsert.Enabled = permitted("liv_unit", "Insert")
            .Gsel1.gEdit.Enabled = permitted("liv_unit", "Update")
            .Gsel1.gDelete.Enabled = permitted("liv_unit", "Delete")
            liv_unit_Enabler(False)
            '0. location,
            .NumericUpDown1.DataBindings.Add("Value", ds_liv_unit, "liv_unit.beds") '1. beds,
            .NumericUpDown2.DataBindings.Add("Value", ds_liv_unit, "liv_unit.femalebeds")
            .NumericUpDown3.DataBindings.Add("Value", ds_liv_unit, "liv_unit.malebeds")
            .CheckBox1.DataBindings.Add("Checked", ds_liv_unit, "liv_unit.xturnal") '4. xturnal, 
            '5. livunit_key 


            .Gsel2.DataGrid.DataSource = ds_Stays
            .Gsel2.DataGrid.DataMember = "Stays"

            Dim ts2 As New DataGridTableStyle
            ts2.MappingName = "Stays"

            FormatGsel("Stays", .GSel2)

            Dim myDataCol21 As New DataGridTextBoxColumn
            Dim myDataCol22 As New DataGridComboBoxColumn
            Dim myDataCol23 As New DataGridComboBoxColumn
            ' 0. space(10) as space, 
            ' 1. rtrim(clients.lname)+', '+rtrim(clients.fname)+' '+ rtrim(clients.mname) as clifull,
            ' 2. arrived, 
            ' 3. leftdate, 
            ' 4. liv_unit.location, 
            ' 5. chargeable, 
            ' 6. hasbed_key, 
            ' 7. wentto_key, 
            ' 8. stays.livunit_key, 
            ' 9. stays.client_key, 
            '10. rtrim(clients.lname)+' '+ rtrim(clients.fname)+' '+ rtrim(clients.mname) as fullname,
            '11. stay_key 

            With ts2.GridColumnStyles
                'ts2.GridColumnStyles.Add(New ClickableBooleanColumn)
                Dim myDataCol24 As New DataGridBoolColumn
                myDataCol24.NullText = False
                myDataCol24.AllowNull = False
                'ts2.GridColumnStyles.Add(New DataGridBoolColumn)
                ts2.GridColumnStyles.Add(myDataCol24)
                With .Item(0)
                    .HeaderText = "Billable?"
                    .MappingName = "chargeable"
                    .Width = 0.07 * oCensus.Gsel2.DataGrid.Width
                    .NullText = String.Empty
                End With

                For z = 0 To allClient.GetUpperBound(0)
                    myDataCol22.ComboBox.Items.Add(allClient(z).clifull)
                Next
                myDataCol22.ComboBox.Name = "clipicker"
                myDataCol22.ComboBox.Height = 40 '0.8 * .Gsel2.DataGrid.PreferredRowHeight '(0.5 * myDataCol22.ComboBox.Height) + myDataCol22.ComboBox.Height
                myDataCol22.ComboBox.Width = 0.28 * oCensus.Gsel2.DataGrid.Width
                ts2.GridColumnStyles.Add(myDataCol22)
                With .Item(1)
                    .HeaderText = "Person"
                    .MappingName = "clifull"
                    .Width = 0.3 * oCensus.Gsel2.DataGrid.Width '50 '.Gsel2.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts2.GridColumnStyles.Add(New DataGridDatePickerColumn)
                With .Item(2)
                    .HeaderText = "Arrived"
                    .MappingName = "arrived"
                    .Width = 0.15 * oCensus.Gsel2.DataGrid.Width '50 '.Gsel2.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts2.GridColumnStyles.Add(New DataGridDatePickerColumn)
                With .Item(3)
                    .HeaderText = "Left"
                    .MappingName = "leftdate"
                    .Width = 0.15 * oCensus.Gsel2.DataGrid.Width '50 '.Gsel2.DataGrid.Width
                    .NullText = String.Empty
                End With
                For z = 0 To AllLivUnit.GetUpperBound(0)
                    myDataCol23.ComboBox.Items.Add(AllLivUnit(z).Location)
                Next
                myDataCol23.ComboBox.Name = "livupick"
                myDataCol23.ComboBox.Height = 40 '0.8 * .Gsel2.DataGrid.PreferredRowHeight '(0.5 * myDataCol23.ComboBox.Height) + myDataCol23.ComboBox.Height
                myDataCol23.ComboBox.Width = 0.22 * oCensus.Gsel2.DataGrid.Width
                ts2.GridColumnStyles.Add(myDataCol23)
                Dim sDate As String = Format(Today, "MMMM dd, yyyy") ', "dd/MM/yy")
                With .Item(4)
                    .HeaderText = "at on " + sDate
                    .MappingName = "location"
                    .Width = 0.25 * oCensus.Gsel2.DataGrid.Width '50 '.Gsel2.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts2.GridColumnStyles.Add(myDataCol21)
                oCensus.Gsel2.DataGrid.TableStyles.Add(ts2)
                '.Gsel2.DataGrid.PreferredRowHeight = 50
            End With
            .Gsel2.DataGrid.CaptionVisible = False

            Dim mi As MethodInfo = .Gsel2.DataGrid.GetType().GetMethod("get_DataGridRows", BindingFlags.FlattenHierarchy Or BindingFlags.IgnoreCase Or BindingFlags.Instance Or BindingFlags.NonPublic Or BindingFlags.Public Or BindingFlags.Static)

            Dim dgra As System.Array = CType(mi.Invoke(.Gsel2.DataGrid, Nothing), System.Array)

            'rowObjects = New ArrayList()
            Dim dgrr As Object
            For Each dgrr In dgra
                If dgrr.ToString().EndsWith("DataGridRelationshipRow") = True Then
                    dgrr.height = 30
                    'rowObjects.Add(dgrr)
                End If
            Next dgrr

            .GSel2.gInsert.Enabled = permitted("Stays", "Insert")
            .GSel2.gEdit.Enabled = permitted("Stays", "Update")
            .GSel2.gDelete.Enabled = permitted("Stays", "Delete")
            'Add Databindings here

            .Gsel3.DataGrid.DataSource = ds_Stays2
            .Gsel3.DataGrid.DataMember = "Stays2"

            Dim ts3 As New DataGridTableStyle
            ts3.MappingName = "Stays2"

            FormatGsel("Stays2", .GSel3)

            Dim myDatacol31 As New DataGridTextBoxColumn
            Dim myDataCol32 As New DataGridComboBoxColumn
            Dim myDataCol33 As New DataGridComboBoxColumn
            Dim myDataCol34 As New DataGridComboBoxColumn
            'declare .columncontrols[5]
            '.columncontrols[1]="datebox"
            '.columncontrols[2]="livupick"
            '.columncontrols[3]="datebox"
            '.columncontrols[4]="livupick"
            '.columncontrols[5]="livupick"

            '0. arrived,
            '1. isnull(nowat.location,'') as nowat,
            '2. leftdate,
            '3. isnull(wentto.location,'') as wentto,
            '4. isnull(hasbed.location,'') as hasbed,
            '5. hasbed_key,
            '6. wentto_key,
            '7. stays.livunit_key,
            '8. stays.client_key,
            '9. stay_key from 

            With ts3.GridColumnStyles
                ts3.GridColumnStyles.Add(New DataGridDatePickerColumn)
                With .Item(0)
                    .HeaderText = "Arrived"
                    .MappingName = "arrived"
                    .Width = 0.15 * oCensus.Gsel3.DataGrid.Width '50 '.Gsel3.DataGrid.Width
                    .NullText = String.Empty
                End With
                For z = 0 To AllLivUnit.GetUpperBound(0)
                    myDataCol32.ComboBox.Items.Add(AllLivUnit(z).Location)
                    myDataCol33.ComboBox.Items.Add(AllLivUnit(z).Location)
                    myDataCol34.ComboBox.Items.Add(AllLivUnit(z).Location)
                Next
                myDataCol32.ComboBox.Name = "nowatcombo"
                myDataCol32.ComboBox.Height = 40 '0.8 * .Gsel2.DataGrid.PreferredRowHeight '(0.5 * myDataCol23.ComboBox.Height) + myDataCol23.ComboBox.Height
                myDataCol32.ComboBox.Width = 0.22 * oCensus.GSel3.DataGrid.Width
                ts3.GridColumnStyles.Add(myDataCol32)
                With .Item(1)
                    .HeaderText = "at Residence"
                    .MappingName = "nowat"
                    .Width = 0.25 * oCensus.GSel3.DataGrid.Width '50 '.Gsel2.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts3.GridColumnStyles.Add(New DataGridDatePickerColumn)
                With .Item(2)
                    .HeaderText = "Left"
                    .MappingName = "leftdate"
                    .Width = 0.15 * oCensus.Gsel3.DataGrid.Width '50 '.Gsel3.DataGrid.Width
                    .NullText = String.Empty
                End With
                myDataCol33.ComboBox.Name = "wentto"
                myDataCol33.ComboBox.Height = 40 '0.8 * .Gsel2.DataGrid.PreferredRowHeight '(0.5 * myDataCol23.ComboBox.Height) + myDataCol23.ComboBox.Height
                myDataCol33.ComboBox.Width = 0.22 * oCensus.GSel3.DataGrid.Width
                ts3.GridColumnStyles.Add(myDataCol33)
                With .Item(3)
                    .HeaderText = "to go to"
                    .MappingName = "wentto"
                    .Width = 0.25 * oCensus.GSel3.DataGrid.Width '50 '.Gsel2.DataGrid.Width
                    .NullText = String.Empty
                End With
                myDataCol34.ComboBox.Name = "prires"
                myDataCol34.ComboBox.Height = 40 '0.8 * .Gsel2.DataGrid.PreferredRowHeight '(0.5 * myDataCol23.ComboBox.Height) + myDataCol23.ComboBox.Height
                myDataCol34.ComboBox.Width = 0.22 * oCensus.GSel3.DataGrid.Width
                ts3.GridColumnStyles.Add(myDataCol34)
                With .Item(3)
                    .HeaderText = "Primary Residence"
                    .MappingName = "hasbed"
                    .Width = 0.25 * oCensus.GSel3.DataGrid.Width '50 '.Gsel2.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts3.GridColumnStyles.Add(myDatacol31)
                oCensus.Gsel3.DataGrid.TableStyles.Add(ts3)
            End With
            .Gsel3.DataGrid.CaptionVisible = False


            .Gsel3.gInsert.Enabled = permitted("Stays", "Insert")
            .Gsel3.gEdit.Enabled = permitted("Stays", "Update")
            .Gsel3.gDelete.Enabled = permitted("Stays", "Delete")
            Stays2_Enabler(False)
            'Add Databindings here

            .Gsel4.DataGrid.DataSource = ds_Census
            .Gsel4.DataGrid.DataMember = "Census"

            Dim ts4 As New DataGridTableStyle
            ts4.MappingName = "Census"
            Dim myDataCol41 As New DataGridTextBoxColumn

            FormatGsel("Census", .GSel4)

            ' 0. ddate, 
            ' 1. isnull(nowat.location,'{Total}') as nowat, "
            ' 2. census.beds, 
            ' 3. males, 
            ' 4. females, 
            ' 5. people, 
            ' 6. vacant, 
            ' 7. athome, 
            ' 8. athospital, 
            ' 9. atinfirmry, 
            '10. reserved, 
            '11. census.femalebeds, 
            '12. femhome, 

            With ts4.GridColumnStyles
                ' 0. ddate,
                ts4.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(0)
                    .HeaderText = "Date"
                    .MappingName = "ddate"
                    .Width = 0.07 * oCensus.Gsel4.DataGrid.Width '50 '.Gsel4.DataGrid.Width
                    .NullText = String.Empty
                End With
                ' 1. isnull(nowat.location,'{Total}') as nowat,
                ts4.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(1)
                    .HeaderText = "Units"
                    .MappingName = "nowat"
                    .Width = 0.15 * oCensus.Gsel4.DataGrid.Width '50 '.Gsel4.DataGrid.Width
                    .NullText = String.Empty
                End With
                ' 2. Census.beds, 
                ts4.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(2)
                    .HeaderText = "Beds"
                    .MappingName = "beds"
                    .Width = 0.07 * oCensus.Gsel4.DataGrid.Width '50 '.Gsel4.DataGrid.Width
                    .NullText = String.Empty
                End With
                ' 3. females, 
                ts4.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(3)
                    .HeaderText = "Females"
                    .MappingName = "females"
                    .Width = 0.07 * oCensus.Gsel4.DataGrid.Width '50 '.Gsel4.DataGrid.Width
                    .NullText = String.Empty
                End With
                ' 4. males, 
                ts4.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(4)
                    .HeaderText = "Males"
                    .MappingName = "males"
                    .Width = 0.07 * oCensus.Gsel4.DataGrid.Width '50 '.Gsel4.DataGrid.Width
                    .NullText = String.Empty
                End With
                ' 5. people, 
                ts4.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(5)
                    .HeaderText = "People"
                    .MappingName = "people"
                    .Width = 0.07 * oCensus.Gsel4.DataGrid.Width '50 '.Gsel4.DataGrid.Width
                    .NullText = String.Empty
                End With
                ' 6. vacant, 
                ts4.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(6)
                    .HeaderText = "Vacant"
                    .MappingName = "vacant"
                    .Width = 0.07 * oCensus.Gsel4.DataGrid.Width '50 '.Gsel4.DataGrid.Width
                    .NullText = String.Empty
                End With
                ' 7. athome, 
                ts4.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(7)
                    .HeaderText = "Home"
                    .MappingName = "athome"
                    .Width = 0.07 * oCensus.Gsel4.DataGrid.Width '50 '.Gsel4.DataGrid.Width
                    .NullText = String.Empty
                End With
                ' 8. athospital, 
                ts4.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(8)
                    .HeaderText = "Hospital"
                    .MappingName = "athospital"
                    .Width = 0.07 * oCensus.Gsel4.DataGrid.Width '50 '.Gsel4.DataGrid.Width
                    .NullText = String.Empty
                End With
                ' 9. atinfirmry, 
                ts4.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(9)
                    .HeaderText = "Infirimary"
                    .MappingName = "atinfirmry"
                    .Width = 0.07 * oCensus.Gsel4.DataGrid.Width '50 '.Gsel4.DataGrid.Width
                    .NullText = String.Empty
                End With
                '10. reserved, 
                ts4.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(10)
                    .HeaderText = "Reserved"
                    .MappingName = "reserved"
                    .Width = 0.07 * oCensus.Gsel4.DataGrid.Width '50 '.Gsel4.DataGrid.Width
                    .NullText = String.Empty
                End With

                ts4.GridColumnStyles.Add(myDataCol41)
                oCensus.Gsel4.DataGrid.TableStyles.Add(ts4)
            End With
            .Gsel4.DataGrid.CaptionVisible = False


            .GSel4.gInsert.Enabled = permitted("Census", "Insert")
            .GSel4.gEdit.Enabled = permitted("Census", "Update")
            .GSel4.gDelete.Enabled = permitted("Census", "Delete")
            Census_Enabler(False)
            'Add Databindings here

            .DateTimePicker1.Value = DateAdd(DateInterval.Day, -1, Today)
        End With 'oCensus


    End Sub
    Private Sub SetInitialTransactionState()
        liv_unit_TransCommitted = True
        Stays_TransCommitted = True
        Stays2_TransCommitted = True
        Census_TransCommitted = True
        StaysCalc_TransCommitted = True

    End Sub
    Private Sub StartLivUnitTransaction()
        Get_liv_unit_Connection()
        liv_unit_Trans = liv_unit_Connection.BeginTransaction(IsolationLevel.ReadUncommitted)
        liv_unit_Cmd.Transaction = liv_unit_Trans
        liv_unit_TransCommitted = False

    End Sub
    Private Sub Load_liv_unit_Data()
        Dim tq As String

        If liv_unit_TransCommitted Then
            StartLivUnitTransaction()
        End If

        '0. location,
        '1. beds,
        '2. femalebeds,
        '3. malebeds,
        '4. xturnal, 
        '5. livunit_key 

        tq = "select location,beds,femalebeds,malebeds, xturnal, livunit_key from liv_unit order by liv_unit.location"
        Try
            liv_unit_Cmd.CommandText = tq
            da_liv_unit.SelectCommand = liv_unit_Cmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(da_liv_unit)
            da_liv_unit.Fill(ds_liv_unit, "liv_unit")
            Try
                da_liv_unit.InsertCommand = cb.GetInsertCommand()
            Catch ex As Exception
                MsgBox("Unable to create Insert command for liv_unit", MsgBoxStyle.OkOnly)
            End Try
            Try
                da_liv_unit.UpdateCommand = cb.GetUpdateCommand()
            Catch ex As Exception
                MsgBox("Unable to create Update Command for liv_unit")
                'Dim tq As String
                'tq = "UPDATE ENROLL SET TITLE=?, PROVIDER=?, ENROLL_KEY=? "

                'da_liv_unit.UpdateCommand = New OdbcCommand(tq, liv_unit_Connection)
                ' 0. TITLE, 
                'da_liv_unit.UpdateCommand.Parameters.Add("@TITLE", OdbcType.Char)
                'da_liv_unit.UpdateCommand.Parameters(0).SourceColumn = "TITLE"
                ' 1. PROVIDER, 
                'da_liv_unit.UpdateCommand.Parameters.Add("@PROVIDER", OdbcType.Char)
                'da_liv_unit.UpdateCommand.Parameters(1).SourceColumn = "PROVIDER"
                ' 2. START, 
                'da_liv_unit.UpdateCommand.Parameters.Add("@START", OdbcType.DateTime)
                'da_liv_unit.UpdateCommand.Parameters(2).SourceColumn = "START"
                'da_liv_unit.UpdateCommand.Parameters.Add("@ENROLL_KEY", OdbcType.Int)
                'da_liv_unit.UpdateCommand.Parameters(16).SourceColumn = "ENROLL_KEY"
                'da_liv_unit.UpdateCommand.Transaction = da_liv_unit.InsertCommand.Transaction

            End Try
            Try
                da_liv_unit.DeleteCommand = cb.GetDeleteCommand()
            Catch ex As Exception
                MsgBox("Unable to create Delete Command for liv_unit")
                'da_liv_unit.DeleteCommand = New OdbcCommand("DELETE liv_unit WHERE liv_unit_KEY = ?", liv_unit_Connection)
                'da_liv_unit.DeleteCommand.Parameters.Add("@SERVOBJ_KEY", OdbcType.Int)
                'da_liv_unit.DeleteCommand.Parameters(0).Value = "SERVOBJ_KEY"
                'da_liv_unit.DeleteCommand.Transaction = da_liv_unit.InsertCommand.Transaction
            End Try
        Catch ex As Exception
            MsgBox("Error: Unable to access liv_unit - " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select liv_unit")
        End Try
    End Sub
    Private Function Get_liv_unit_Connection() As OdbcConnection
        Try
            liv_unit_Connection.Open()
            liv_unit_Cmd = liv_unit_Connection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection for liv_unit table" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return liv_unit_Connection
    End Function
    Private Sub StartStaysTransaction()
        Get_Stays_Connection()
        Stays_Trans = Stays_Connection.BeginTransaction(IsolationLevel.ReadUncommitted)
        Stays_Cmd.Transaction = Stays_Trans
        Stays_TransCommitted = False

    End Sub
    Private Sub Load_Stays_Data()
        Dim tq As String

        If Stays_TransCommitted Then
            StartStaysTransaction()
        End If

        ' 0. space(10) as space, 
        ' 1. rtrim(clients.lname)+', '+rtrim(clients.fname)+' '+ rtrim(clients.mname) as clifull,
        ' 2. arrived, 
        ' 3. leftdate, 
        ' 4. liv_unit.location, 
        ' 5. chargeable, 
        ' 6. hasbed_key, 
        ' 7. wentto_key, 
        ' 8. stays.livunit_key, 
        ' 9. stays.client_key, 
        '10. rtrim(clients.lname)+' '+ rtrim(clients.fname)+' '+ rtrim(clients.mname) as fullname,
        '11. stay_key 

        tq = "select space(10) as space, rtrim(clients.lname)+', '+rtrim(clients.fname)+' '+ rtrim(clients.mname) as clifull,arrived,leftdate,liv_unit.location,chargeable,hasbed_key,wentto_key,stays.livunit_key,stays.client_key,"
        tq = tq + "rtrim(clients.lname)+' '+ rtrim(clients.fname)+' '+ rtrim(clients.mname) as fullname,stay_key from stays join clients on stays.client_key=clients.client_key join liv_unit on stays.livunit_key=liv_unit.livunit_key where "
        tq = tq + "( (leftdate='01/01/1900' or leftdate > getdate() ) and "
        tq = tq + "(arrived<>'01/01/1900' and arrived <= getdate() ) ) order by fullname"

        If AllLivUnit(Math.Max(0, oCensus.ComboBox1.SelectedIndex)).LivUnitKey > 0 Then '&& zero not a real key
            tq = "select space(10) as space, rtrim(clients.lname)+', '+rtrim(clients.fname)+' '+ rtrim(clients.mname) as clifull,arrived,leftdate,liv_unit.location,chargeable,hasbed_key,wentto_key,stays.livunit_key,stays.client_key,"
            tq = tq + "rtrim(clients.lname)+' '+ rtrim(clients.fname)+' '+ rtrim(clients.mname) as fullname,stay_key from stays join clients on stays.client_key=clients.client_key join liv_unit on stays.livunit_key=liv_unit.livunit_key "
            tq = tq + "where stays.livunit_key=" + AllLivUnit(oCensus.ComboBox1.SelectedIndex).LivUnitKey.ToString.Trim + " and "
            tq = tq + "( (leftdate='01/01/1900' or leftdate > getdate() ) and "
            tq = tq + "(arrived<>'01/01/1900' and arrived <= getdate() ) ) order by fullname"
        Else
            tq = "select space(10) as space, rtrim(clients.lname)+', '+rtrim(clients.fname)+' '+ rtrim(clients.mname) as clifull,arrived,leftdate,liv_unit.location,chargeable,hasbed_key,wentto_key,stays.livunit_key,stays.client_key,"
            tq = tq + "rtrim(clients.lname)+' '+ rtrim(clients.fname)+' '+ rtrim(clients.mname) as fullname,stay_key from stays join clients on stays.client_key=clients.client_key join liv_unit on stays.livunit_key=liv_unit.livunit_key where "
            '    tq=tq+"where leftdate='01/01/1900' order by fullname"
            tq = tq + "( (leftdate='01/01/1900' or leftdate > getdate() ) and "
            tq = tq + "(arrived<>'01/01/1900' and arrived <= getdate() ) ) order by fullname"
        End If

        Try
            Stays_Cmd.CommandText = tq
            da_Stays.SelectCommand = Stays_Cmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(da_Stays)
            da_Stays.Fill(ds_Stays, "Stays")
            Try
                da_Stays.InsertCommand = cb.GetInsertCommand()
            Catch ex As Exception
                tq = "Insert Stays (arrived, leftdate, chargeable, hasbed_key, wentto_key, livunit_key, client_key, stay_key) Values (?,?,?, ?, ?, ?, ?, ?)"
                da_Stays.InsertCommand = New OdbcCommand(tq, Stays_Connection)
                da_Stays.InsertCommand.Transaction = da_Stays.SelectCommand.Transaction
            End Try
            Try
                da_Stays.UpdateCommand = cb.GetUpdateCommand()
            Catch ex As Exception
                tq = "UPDATE STAYS set arrived=?, leftdate=?, chargeable=?, hasbed_key=?, wentto_key=?, livunit_key=?, client_key=? where stay_key=? "
                da_Stays.UpdateCommand = New OdbcCommand(tq, Stays_Connection)
                'ARRIVED, 
                da_Stays.UpdateCommand.Parameters.Add("@ARRIVED", OdbcType.DateTime)
                da_Stays.UpdateCommand.Parameters(0).SourceColumn = "ARRIVED"
                'LEFTDATE, 
                da_Stays.UpdateCommand.Parameters.Add("@LEFTDATE", OdbcType.DateTime)
                da_Stays.UpdateCommand.Parameters(1).SourceColumn = "LEFTDATE"
                'CHARGEABLE, 
                da_Stays.UpdateCommand.Parameters.Add("@CHARGEABLE", OdbcType.Bit)
                da_Stays.UpdateCommand.Parameters(2).SourceColumn = "CHARGEABLE"
                'HASBED_KEY, 
                da_Stays.UpdateCommand.Parameters.Add("@HASBED_KEY", OdbcType.Int)
                da_Stays.UpdateCommand.Parameters(3).SourceColumn = "HASBED_KEY"
                'WENTTO_KEY, 
                da_Stays.UpdateCommand.Parameters.Add("@WENTTO_KEY", OdbcType.Int)
                da_Stays.UpdateCommand.Parameters(4).SourceColumn = "WENTTO_KEY"
                'LIVUNIT_KEY, 
                da_Stays.UpdateCommand.Parameters.Add("@LIVUNIT_KEY", OdbcType.Int)
                da_Stays.UpdateCommand.Parameters(5).SourceColumn = "LIVUNIT_KEY"
                'CLIENT_KEY 
                da_Stays.UpdateCommand.Parameters.Add("@CLIENT_KEY", OdbcType.Int)
                da_Stays.UpdateCommand.Parameters(6).SourceColumn = "CLIENT_KEY"
                'STAY_KEY
                da_Stays.UpdateCommand.Parameters.Add("@STAY_KEY", OdbcType.Int)
                da_Stays.UpdateCommand.Parameters(7).SourceColumn = "STAY_KEY"
                da_Stays.UpdateCommand.Transaction = da_Stays.InsertCommand.Transaction
            End Try
            Try
                da_Stays.DeleteCommand = cb.GetDeleteCommand()
            Catch ex As Exception
                da_Stays.DeleteCommand = New OdbcCommand("DELETE Stays WHERE STAY_KEY = ?", Stays_Connection)
                da_Stays.DeleteCommand.Parameters.Add("@STAY_KEY", OdbcType.Int)
                da_Stays.DeleteCommand.Parameters(0).Value = "STAY_KEY"
                da_Stays.DeleteCommand.Transaction = da_Stays.InsertCommand.Transaction
            End Try
        Catch ex As Exception
            MsgBox("Error: Unable to access Stays - " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Stays")
        End Try

    End Sub
    Private Function Get_Stays_Connection() As OdbcConnection
        Try
            Stays_Connection.Open()
            Stays_Cmd = Stays_Connection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection for Stays table" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return Stays_Connection
    End Function
    Private Sub StartStays2Transaction()
        Get_Stays2_Connection()
        Stays2_Trans = Stays2_Connection.BeginTransaction(IsolationLevel.ReadUncommitted)
        Stays2_Cmd.Transaction = Stays2_Trans
        Stays2_TransCommitted = False

    End Sub
    Private Sub Load_Stays2_Data()
        Dim tq As String

        If Stays2_TransCommitted Then
            StartStays2Transaction()
        End If

        '0. arrived,
        '1. isnull(nowat.location,'') as nowat,
        '2. leftdate,
        '3. isnull(wentto.location,'') as wentto,
        '4. isnull(hasbed.location,'') as hasbed,
        '5. hasbed_key,
        '6. wentto_key,
        '7. stays.livunit_key,
        '8. stays.client_key,
        '9. stay_key from 

        If oCensus.ComboBox2.SelectedIndex >= 0 Then
            tq = "select arrived,isnull(nowat.location,'') as nowat,leftdate,isnull(wentto.location,'') as wentto,isnull(hasbed.location,'') as hasbed,hasbed_key,wentto_key,stays.livunit_key,stays.client_key,stay_key from stays left outer join clients on "
            tq = tq + "stays.client_key=clients.client_key left outer join liv_unit as nowat on stays.livunit_key=nowat.livunit_key left outer join liv_unit as hasbed on stays.hasbed_key=hasbed.livunit_key left outer join liv_unit as wentto on "
            tq = tq + "stays.wentto_key=wentto.livunit_key where stays.client_key='" + allClient(oCensus.ComboBox2.SelectedIndex).clikey.ToString.Trim + "' order by arrived desc"
        Else
            Dim ThisCli As Integer
            If openclikey > 0 Then
                ThisCli = openclikey
            Else
                ThisCli = allClient(0).clikey
            End If
            tq = "select title, provider, enroll_key from enroll where client_key=" & ThisCli.ToString.Trim & " order by start"
            tq = "select arrived,isnull(nowat.location,'') as nowat,leftdate,isnull(wentto.location,'') as wentto,isnull(hasbed.location,'') as hasbed,hasbed_key,wentto_key,stays.livunit_key,stays.client_key,stay_key from stays left outer join clients on "
            tq = tq + "stays.client_key=clients.client_key left outer join liv_unit as nowat on stays.livunit_key=nowat.livunit_key left outer join liv_unit as hasbed on stays.hasbed_key=hasbed.livunit_key left outer join liv_unit as wentto on "
            tq = tq + "stays.wentto_key=wentto.livunit_key where stays.client_key=-999999 order by arrived desc"
        End If

        Try
            Stays2_Cmd.CommandText = tq
            da_Stays2.SelectCommand = Stays2_Cmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(da_Stays2)
            da_Stays2.Fill(ds_Stays2, "Stays2")
            Try
                da_Stays2.InsertCommand = cb.GetInsertCommand()
            Catch ex As Exception
                MsgBox("Unable to create Insert command for Stays2", MsgBoxStyle.OkOnly)
                '0. ARRIVED,
                '2. LEFTDATE,
                '5. HASBED_KEY,
                '6. WENTTO_KEY,
                '7. STAYS.LIVUNIT_KEY,
                '8. STAYS.CLIENT_KEY,
                '9. STAY_KEY 
            End Try
            Try
                da_Stays2.UpdateCommand = cb.GetUpdateCommand()
            Catch ex As Exception
                tq = "UPDATE STAYS SET ARRIVED=?,LEFTDATE=?,HASBED_KEY=?,WENTTO_KEY=?,LIVUNIT_KEY=?,CLIENT_KEY=? where STAY_KEY=? "
                da_Stays2.UpdateCommand = New OdbcCommand(tq, Stays2_Connection)
                '0. ARRIVED,
                da_Stays2.UpdateCommand.Parameters.Add("@ARRIVED", OdbcType.DateTime)
                da_Stays2.UpdateCommand.Parameters(0).SourceColumn = "ARRIVED"
                '2. LEFTDATE,
                da_Stays2.UpdateCommand.Parameters.Add("@LEFTDATE", OdbcType.DateTime)
                da_Stays2.UpdateCommand.Parameters(1).SourceColumn = "LEFTDATE"
                '5. HASBED_KEY,
                da_Stays2.UpdateCommand.Parameters.Add("@HASBED_KEY", OdbcType.Int)
                da_Stays2.UpdateCommand.Parameters(2).SourceColumn = "HASBED_KEY"
                '6. WENTTO_KEY,
                da_Stays2.UpdateCommand.Parameters.Add("@WENTTO_KEY", OdbcType.Int)
                da_Stays2.UpdateCommand.Parameters(3).SourceColumn = "WENTTO_KEY"
                '7. STAYS.LIVUNIT_KEY,
                da_Stays2.UpdateCommand.Parameters.Add("@LIVUNIT_KEY", OdbcType.Int)
                da_Stays2.UpdateCommand.Parameters(4).SourceColumn = "LIVUNIT_KEY"
                '8. STAYS.CLIENT_KEY,
                da_Stays2.UpdateCommand.Parameters.Add("@CLIENT_KEY", OdbcType.Int)
                da_Stays2.UpdateCommand.Parameters(5).SourceColumn = "CLIENT_KEY"
                '9. STAY_KEY 
                da_Stays2.UpdateCommand.Parameters.Add("@STAY_KEY", OdbcType.Int)
                da_Stays2.UpdateCommand.Parameters(6).SourceColumn = "STAY_KEY"
                da_Stays2.UpdateCommand.Transaction = da_Stays2.InsertCommand.Transaction

            End Try
            Try
                da_Stays2.DeleteCommand = cb.GetDeleteCommand()
            Catch ex As Exception
                da_Stays2.DeleteCommand = New OdbcCommand("DELETE Stays WHERE Stay_KEY = ?", Stays2_Connection)
                da_Stays2.DeleteCommand.Parameters.Add("@STAY_KEY", OdbcType.Int)
                da_Stays2.DeleteCommand.Parameters(0).Value = "STAY_KEY"
                da_Stays2.DeleteCommand.Transaction = da_Stays2.InsertCommand.Transaction
            End Try
        Catch ex As Exception
            MsgBox("Error: Unable to access Stays2 - " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Stays2")
        End Try
    End Sub
    Private Function Get_Stays2_Connection() As OdbcConnection
        Try
            Stays2_Connection.Open()
            Stays2_Cmd = Stays2_Connection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection for Stays2 table" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return Stays2_Connection
    End Function
    Private Sub StartCensusTransaction()
        Get_Census_Connection()
        Census_Trans = Census_Connection.BeginTransaction(IsolationLevel.ReadUncommitted)
        Census_Cmd.Transaction = Census_Trans
        Census_TransCommitted = False

    End Sub
    Private Sub Load_Census_Data()
        Dim tq As String

        If Census_TransCommitted Then
            StartCensusTransaction()
        End If

        ' 0. ddate, 
        ' 1. isnull(nowat.location,'{Total}') as nowat, "
        ' 2. census.beds, 
        ' 3. males, 
        ' 4. females, 
        ' 5. people, 
        ' 6. vacant, 
        ' 7. athome, 
        ' 8. athospital, 
        ' 9. atinfirmry, 
        '10. reserved, 
        '11. census.femalebeds, 
        '12. femhome, 
        '13. femhosp, 
        '14. feminfrm, 
        '15. femresrv, 
        '16. femvacant, 
        '17. census.malebeds, 
        '18. malehome, 
        '19. malehosp, 
        '20. maleinfrm, 
        '21. maleresrv, 
        '22. malevacant, 
        '23. census_key "

        tq = "select "
        tq = tq + "ddate, isnull(nowat.location,'{Total}') as nowat, "
        tq = tq + "census.beds, males, females, people, vacant, athome, athospital, atinfirmry, reserved, "
        tq = tq + "census.femalebeds, femhome, femhosp, feminfrm, femresrv, femvacant, "
        tq = tq + "census.malebeds, malehome, malehosp, maleinfrm, maleresrv, malevacant, "
        tq = tq + "census_key "
        tq = tq + "	from census left outer join liv_unit as nowat on census.livunit_key=nowat.livunit_key "
        tq = tq + " where ddate=(select top 1 ddate from census order by ddate desc) "
        tq = tq + " order by nowat"

        Try
            Census_Cmd.CommandText = tq
            da_Census.SelectCommand = Census_Cmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(da_Census)
            da_Census.Fill(ds_Census, "Census")
            Try
                da_Census.InsertCommand = cb.GetInsertCommand()
            Catch ex As Exception
                MsgBox("Unable to create Insert command for Census", MsgBoxStyle.OkOnly)
            End Try
            Try
                da_Census.UpdateCommand = cb.GetUpdateCommand()
            Catch ex As Exception
                MsgBox("Unable to create Update Command for Census")
                'Dim tq As String
                'tq = "UPDATE ENROLL SET TITLE=?, PROVIDER=?, ENROLL_KEY=? "

                'da_Census.UpdateCommand = New OdbcCommand(tq, Census_Connection)
                ' 0. TITLE, 
                'da_Census.UpdateCommand.Parameters.Add("@TITLE", OdbcType.Char)
                'da_Census.UpdateCommand.Parameters(0).SourceColumn = "TITLE"
                ' 1. PROVIDER, 
                'da_Census.UpdateCommand.Parameters.Add("@PROVIDER", OdbcType.Char)
                'da_Census.UpdateCommand.Parameters(1).SourceColumn = "PROVIDER"
                ' 2. START, 
                'da_Census.UpdateCommand.Parameters.Add("@START", OdbcType.DateTime)
                'da_Census.UpdateCommand.Parameters(2).SourceColumn = "START"
                'da_Census.UpdateCommand.Parameters.Add("@ENROLL_KEY", OdbcType.Int)
                'da_Census.UpdateCommand.Parameters(16).SourceColumn = "ENROLL_KEY"
                'da_Census.UpdateCommand.Transaction = da_Census.InsertCommand.Transaction

            End Try
            Try
                da_Census.DeleteCommand = cb.GetDeleteCommand()
            Catch ex As Exception
                MsgBox("Unable to create Delete Command for Census")
                'da_Census.DeleteCommand = New OdbcCommand("DELETE Census WHERE Census_KEY = ?", Census_Connection)
                'da_Census.DeleteCommand.Parameters.Add("@SERVOBJ_KEY", OdbcType.Int)
                'da_Census.DeleteCommand.Parameters(0).Value = "SERVOBJ_KEY"
                'da_Census.DeleteCommand.Transaction = da_Census.InsertCommand.Transaction
            End Try
        Catch ex As Exception
            MsgBox("Error: Unable to access Census - " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Census")
        End Try
    End Sub
    Private Function Get_Census_Connection() As OdbcConnection
        Try
            Census_Connection.Open()
            Census_Cmd = Census_Connection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection for Census table" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return Census_Connection
    End Function

    Private Sub liv_unit_Enabler(ByVal param As Boolean)

        With oCensus
            .NumericUpDown1.Enabled = param
            .NumericUpDown2.Enabled = param
            .NumericUpDown3.Enabled = param
            .CheckBox1.Enabled = param
        End With 'oCensus

    End Sub
    Private Sub Stays_Enabler(ByVal param As Boolean)
        oCensus.ComboBox1.Enabled = param
    End Sub
    Private Sub Stays2_Enabler(ByVal param As Boolean)
        oCensus.ComboBox2.Enabled = Not param
    End Sub
    Private Sub Census_Enabler(ByVal param As Boolean)

    End Sub
    Private Sub PerformLogicBindings()
        With oCensus
            AddHandler .GSel1.gInsert.Click, AddressOf ActionOn_Gsel1_Insert_Click
            AddHandler .GSel1.gEdit.Click, AddressOf ActionOn_Gsel1_Edit_Click
            AddHandler .GSel1.gDelete.Click, AddressOf ActionOn_Gsel1_Delete_Click
            AddHandler .GSel1.gOK.Click, AddressOf ActionOn_Gsel1_OK_Click
            AddHandler .GSel1.gCancel.Click, AddressOf ActionOn_Gsel1_Cancel_Click
            AddHandler .ComboBox1.SelectedIndexChanged, AddressOf ActionOn_ComboBox1_SelectedIndexChanged
            AddHandler .GSel3.gInsert.Click, AddressOf ActionOn_Gsel3_Insert_Click
            AddHandler .GSel3.gEdit.Click, AddressOf ActionOn_Gsel3_Edit_Click
            AddHandler .GSel3.gDelete.Click, AddressOf ActionOn_Gsel3_Delete_Click
            AddHandler .GSel3.gOK.Click, AddressOf ActionOn_Gsel3_OK_Click
            AddHandler .GSel3.gCancel.Click, AddressOf ActionOn_Gsel3_Cancel_Click
            AddHandler .Button8.Click, AddressOf ActionOn_Button8_Click
            AddHandler .Button9.Click, AddressOf ActionOn_Button9_Click
            AddHandler .ComboBox2.SelectedIndexChanged, AddressOf ActionOn_ComboBox2_SelectedIndexChanged

        End With 'oCensus
    End Sub
    Friend Sub ActionOn_Gsel1_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCensus
            .GSel1.gDelete.Visible = False
            .GSel1.gInsert.Visible = False
            .GSel1.gEdit.Visible = False
            .GSel1.gOptions.Visible = False
            .GSel1.gCustom.Visible = False
            .GSel1.gOK.Visible = True
            .GSel1.gCancel.Visible = True
            .GSel1.DataGrid.ReadOnly = False
            .GSel1.DataGrid.AllowNavigation = True
            .GSel1.DataGrid.Enabled = True
            Try
                .BindingContext(ds_liv_unit.Tables(0)).EndCurrentEdit()
                .BindingContext(ds_liv_unit.Tables(0)).Position = .BindingContext(ds_liv_unit.Tables(0)).Count - 1
                .BindingContext(ds_liv_unit.Tables(0)).AddNew()
                .BindingContext(ds_liv_unit.Tables(0)).Position = .BindingContext(ds_liv_unit.Tables(0)).Count - 1
                Dim NewRowDex As Integer = .BindingContext(ds_liv_unit.Tables(0)).Position
                Dim z As Integer
                For z = 0 To ds_liv_unit.Tables(0).Columns.Count - 1
                    If ds_liv_unit.Tables(0).Columns(z).DataType.Name = "String" Then
                        ds_liv_unit.Tables(0).Rows(NewRowDex)(z) = ""
                    ElseIf ds_liv_unit.Tables(0).Columns(z).DataType.Name = "Int32" Or _
                           ds_liv_unit.Tables(0).Columns(z).DataType.Name = "Double" Or _
                           ds_liv_unit.Tables(0).Columns(z).DataType.Name = "Single" Then
                        ds_liv_unit.Tables(0).Rows(NewRowDex)(z) = 0
                    ElseIf ds_liv_unit.Tables(0).Columns(z).DataType.Name = "Boolean" Then
                        ds_liv_unit.Tables(0).Rows(NewRowDex)(z) = False
                    ElseIf ds_liv_unit.Tables(0).Columns(z).DataType.Name = "DateTime" Then
                        ds_liv_unit.Tables(0).Rows(NewRowDex)(z) = #1/1/1900#
                    Else
                        MsgBox("Unhandled datatype in Gsel Insert:  " + ds_liv_unit.Tables(0).Columns(z).DataType.Name, MsgBoxStyle.Information + MsgBoxStyle.OkOnly, "Need to Add code to DataGrid1 Insert")
                    End If
                Next
                .GSel1.DataGrid.CurrentRowIndex = .BindingContext(ds_liv_unit.Tables(0)).Count - 1
                .GSel1.DataGrid.Refresh()
                ds_liv_unit.Tables("liv_unit").Rows(.GSel1.DataGrid.CurrentRowIndex)(ds_liv_unit.Tables(0).Columns.Count - 1) = GetaKey("liv_unit")
                liv_unit_Enabler(True)
            Catch ex As Exception
                'No Action Taken
            End Try
        End With 'oCensus

    End Sub 'ActionOn_g1_Insert_Click

    Friend Sub ActionOn_Gsel1_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCensus
            ds_liv_unit.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex).BeginEdit()
            .GSel1.DataGrid.ReadOnly = False
            .GSel1.DataGrid.AllowNavigation = False
            .GSel1.DataGrid.Enabled = True
            .GSel1.DataGrid.Enabled = False
            .GSel1.gDelete.Visible = False
            .GSel1.gInsert.Visible = False
            .GSel1.gEdit.Visible = False
            .GSel1.gCustom.Visible = False
            .GSel1.gOptions.Visible = False
            .GSel1.gOK.Visible = True
            .GSel1.gCancel.Visible = True
        End With 'oCensus

        liv_unit_Enabler(True)

    End Sub 'ActionOn_g1_Edit_Click

    Friend Sub ActionOn_Gsel1_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCensus
            .BindingContext(ds_liv_unit.Tables(0)).RemoveAt(.GSel1.DataGrid.CurrentRowIndex)
            ds_liv_unit.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex).EndEdit()
            da_liv_unit.Update(ds_liv_unit.Tables(0))
        End With 'oCensus

    End Sub 'ActionOn_g1_Delete_Click

    Friend Sub ActionOn_Gsel1_OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCensus
            ds_liv_unit.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex).EndEdit()
            da_liv_unit.Update(ds_liv_unit.Tables(0))
            .GSel1.gDelete.Visible = True
            .GSel1.gInsert.Visible = True
            .GSel1.gEdit.Visible = True
            .GSel1.gCustom.Visible = .GSel1.HasCustom
            .GSel1.gOptions.Visible = .GSel1.HasOptions
            .GSel1.gOK.Visible = False
            .GSel1.gCancel.Visible = False
            .GSel1.gInsert.Enabled = permitted("liv_unit", "Insert")
            .GSel1.gEdit.Enabled = permitted("liv_unit", "Update")
            .GSel1.gDelete.Enabled = permitted("liv_unit", "Delete")
        End With 'oCensus

        liv_unit_Enabler(False)

    End Sub 'ActionOn_g1_OK_Click

    Friend Sub ActionOn_Gsel1_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCensus
            .BindingContext(ds_liv_unit.Tables(0)).CancelCurrentEdit()
            ds_liv_unit.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex).RejectChanges()
            If InEdit Then
                ds_liv_unit.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex).CancelEdit()
            Else
                .BindingContext(ds_liv_unit.Tables(0)).RemoveAt(.GSel1.DataGrid.CurrentRowIndex)
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel1.DataGrid.DataSource, .GSel1.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel1.DataGrid.Refresh()
            .GSel1.gDelete.Visible = True
            .GSel1.gInsert.Visible = True
            .GSel1.gEdit.Visible = True
            .GSel1.gDelete.Enabled = permitted("liv_unit", "Insert")
            .GSel1.gInsert.Enabled = permitted("liv_unit", "Insert")
            .GSel1.gEdit.Enabled = permitted("liv_unit", "Insert")
            .GSel1.gCustom.Visible = .GSel1.HasCustom
            .GSel1.gOptions.Visible = .GSel1.HasOptions
            .GSel1.gOK.Visible = False
            .GSel1.gCancel.Visible = False
        End With 'oCensus

        liv_unit_Enabler(False)

    End Sub 'ActionOn_g1_Cancel_Click
    Private Sub Load_Arrays()
        Dim daRays As New OdbcDataAdapter
        Dim dsRays As New DataSet

        oCmd.CommandText = "select rtrim(location) as livunit_location, livunit_key, xturnal from liv_unit"
        daRays.SelectCommand = oCmd
        Try
            daRays.Fill(dsRays, "livunits")
        Catch ex As Exception
            MsgBox("Error: Unable to select from liv_unit table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select liv_unit")
        End Try
        If dsRays.Tables("livunits").Rows.Count > 0 Then
            Dim RowRays As DataRow
            ReDim AllLivUnit(dsRays.Tables("livunits").Rows.Count)
            AllLivUnit(0).Location = "All Locations"
            AllLivUnit(0).LivUnitKey = 0
            AllLivUnit(0).External = False
            Dim z As Integer = 1
            For Each RowRays In dsRays.Tables("livunits").Rows
                AllLivUnit(z).Location = RowRays("livunit_location").trim
                AllLivUnit(z).LivUnitKey = RowRays("livunit_key")
                AllLivUnit(z).External = RowRays("xturnal")
                z = z + 1
            Next
        End If


    End Sub

    Friend Sub ActionOn_ComboBox1_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCensus
            ds_Stays.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex).EndEdit()
            da_Stays.Update(ds_Stays.Tables(0))
            ds_Stays.Clear()
            Load_Stays_Data()

            Dim mi As MethodInfo = .GSel2.DataGrid.GetType().GetMethod("get_DataGridRows", BindingFlags.FlattenHierarchy Or BindingFlags.IgnoreCase Or BindingFlags.Instance Or BindingFlags.NonPublic Or BindingFlags.Public Or BindingFlags.Static)

            Dim dgra As System.Array = CType(mi.Invoke(.GSel2.DataGrid, Nothing), System.Array)

            'rowObjects = New ArrayList()
            Dim dgrr As Object
            For Each dgrr In dgra
                If dgrr.ToString().EndsWith("DataGridRelationshipRow") = True Then
                    dgrr.height = 30
                    'rowObjects.Add(dgrr)
                End If
            Next dgrr
        End With 'oCensus

    End Sub 'ActionOnComboBox1_SelectedIndexChanged

    Friend Sub ActionOn_Gsel3_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCensus
            .GSel3.gDelete.Visible = False
            .GSel3.gInsert.Visible = False
            .GSel3.gEdit.Visible = False
            .GSel3.gOptions.Visible = .GSel3.HasOptions
            .GSel3.gCustom.Visible = .GSel3.HasCustom
            .GSel3.gOK.Visible = True
            .GSel3.gCancel.Visible = True
            .GSel3.DataGrid.ReadOnly = False
            .GSel3.DataGrid.AllowNavigation = True
            .GSel3.DataGrid.Enabled = True
            Try
                .BindingContext(ds_Stays2.Tables(0)).EndCurrentEdit()
                .BindingContext(ds_Stays2.Tables(0)).Position = .BindingContext(ds_Stays2.Tables(0)).Count - 1
                .BindingContext(ds_Stays2.Tables(0)).AddNew()
                .BindingContext(ds_Stays2.Tables(0)).Position = .BindingContext(ds_Stays2.Tables(0)).Count - 1
                Dim NewRowDex As Integer = .BindingContext(ds_Stays2.Tables(0)).Position
                Dim z As Integer
                For z = 0 To ds_Stays2.Tables(0).Columns.Count - 1
                    If ds_Stays2.Tables(0).Columns(z).DataType.Name = "String" Then
                        ds_Stays2.Tables(0).Rows(NewRowDex)(z) = ""
                    ElseIf ds_Stays2.Tables(0).Columns(z).DataType.Name = "Int32" Or _
                           ds_Stays2.Tables(0).Columns(z).DataType.Name = "Double" Or _
                           ds_Stays2.Tables(0).Columns(z).DataType.Name = "Single" Then
                        ds_Stays2.Tables(0).Rows(NewRowDex)(z) = 0
                    ElseIf ds_Stays2.Tables(0).Columns(z).DataType.Name = "Boolean" Then
                        ds_Stays2.Tables(0).Rows(NewRowDex)(z) = False
                    ElseIf ds_Stays2.Tables(0).Columns(z).DataType.Name = "DateTime" Then
                        ds_Stays2.Tables(0).Rows(NewRowDex)(z) = #1/1/1900#
                    Else
                        MsgBox("Unhandled datatype in Gsel Insert:  " + ds_Stays2.Tables(0).Columns(z).DataType.Name, MsgBoxStyle.Information + MsgBoxStyle.OkOnly, "Need to Add code to DataGrid3 Insert")
                    End If
                Next
                .GSel3.DataGrid.CurrentRowIndex = .BindingContext(ds_Stays2.Tables(0)).Count - 1
                .GSel3.DataGrid.Refresh()
                ds_Stays2.Tables("Stays2").Rows(.GSel3.DataGrid.CurrentRowIndex)(ds_Stays2.Tables(0).Columns.Count - 1) = GetaKey("Stays")
                Stays2_Enabler(True)
            Catch ex As Exception
                'No Action Taken
            End Try
        End With 'oCensus

    End Sub 'ActionOn_g3_Insert_Click

    Friend Sub ActionOn_Gsel3_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCensus
            ds_Stays2.Tables(0).Rows(.GSel3.DataGrid.CurrentRowIndex).BeginEdit()
            .GSel3.DataGrid.ReadOnly = False
            .GSel3.DataGrid.AllowNavigation = False
            .GSel3.DataGrid.Enabled = True
            .GSel3.DataGrid.Enabled = False
            .GSel1.gDelete.Visible = False
            .GSel1.gInsert.Visible = False
            .GSel1.gEdit.Visible = False
            .GSel1.gCustom.Visible = False
            .GSel1.gOptions.Visible = False
            .GSel1.gOK.Visible = True
            .GSel1.gCancel.Visible = True
        End With 'oCensus

        Stays2_Enabler(True)

    End Sub 'ActionOn_g3_Edit_Click

    Friend Sub ActionOn_Gsel3_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCensus
            .BindingContext(ds_Stays2.Tables(0)).RemoveAt(.GSel3.DataGrid.CurrentRowIndex)
            ds_Stays2.Tables(0).Rows(.GSel3.DataGrid.CurrentRowIndex).EndEdit()
            da_Stays2.Update(ds_Stays2.Tables(0))
        End With 'oCensus

    End Sub 'ActionOn_g3_Delete_Click

    Friend Sub ActionOn_Gsel3_OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCensus
            ds_Stays2.Tables(0).Rows(.GSel3.DataGrid.CurrentRowIndex).EndEdit()
            da_Stays2.Update(ds_Stays2.Tables(0))
            .GSel3.gDelete.Visible = True
            .GSel3.gInsert.Visible = True
            .GSel3.gEdit.Visible = True
            .GSel3.gCustom.Visible = .GSel3.HasCustom
            .GSel3.gOptions.Visible = .GSel3.HasOptions
            .GSel3.gOK.Visible = False
            .GSel3.gCancel.Visible = False
            .GSel3.gInsert.Enabled = permitted("Stays", "Insert")
            .GSel3.gEdit.Enabled = permitted("Stays", "Update")
            .GSel3.gDelete.Enabled = permitted("Stays", "Delete")
        End With 'oCensus

        Stays2_Enabler(False)

    End Sub 'ActionOn_g3_OK_Click

    Friend Sub ActionOn_Gsel3_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCensus
            .BindingContext(ds_Stays2.Tables(0)).CancelCurrentEdit()
            ds_Stays2.Tables(0).Rows(.GSel3.DataGrid.CurrentRowIndex).RejectChanges()
            If InEdit Then
                ds_Stays2.Tables(0).Rows(.GSel3.DataGrid.CurrentRowIndex).CancelEdit()
            Else
                .BindingContext(ds_Stays2.Tables(0)).RemoveAt(.GSel3.DataGrid.CurrentRowIndex)
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel3.DataGrid.DataSource, .GSel3.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel3.DataGrid.Refresh()
            .GSel3.gDelete.Visible = True
            .GSel3.gInsert.Visible = True
            .GSel3.gEdit.Visible = True
            .GSel3.gDelete.Enabled = permitted("Stays", "Insert")
            .GSel3.gInsert.Enabled = permitted("Stays", "Insert")
            .GSel3.gEdit.Enabled = permitted("Stays", "Insert")
            .GSel3.gCustom.Visible = .GSel3.HasCustom
            .GSel3.gOptions.Visible = .GSel3.HasOptions
            .GSel3.gOK.Visible = False
            .GSel3.gCancel.Visible = False
        End With 'oCensus

        Stays2_Enabler(False)

    End Sub 'ActionOn_g3_Cancel_Click

    Friend Sub ActionOn_Button8_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        Dim beds, p1, t1, h1, i1, r1, vac1 As Integer
        Dim fbeds, ffp1, fft1, ffh1, ffi1, ffr1, femvac1 As Integer
        Dim mbeds, mmp1, mmt1, mmh1, mmi1, mmr1, mvac1 As Integer
        Dim mcensusdat As Date
        Dim SameHasBedKey As Integer
        Dim vac, femvac, mvac, gotcha As Integer

        If StaysCalc_TransCommitted Then
            Try
                StaysCalc_Connection.Open()
                StaysCalc_Cmd = StaysCalc_Connection.CreateCommand
                StaysCalc_Trans = StaysCalc_Connection.BeginTransaction(IsolationLevel.ReadUncommitted)
                StaysCalc_Cmd.Transaction = StaysCalc_Trans
                StaysCalc_TransCommitted = False
            Catch ex As Exception
                MsgBox("Error:  Unable to open connection for Census table" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
            End Try
        End If

        '*--< Census date defaults to yesterday if user does not enter one
        'With dotNet datetimepicker boxes we don't have to worry about users not entering a 
        ' date value.  Box was defaulted to yesterday in the form init.
        'if ctod(thisform.pageframe1.page4.datebox1.value)<={^1900-01-01}
        '  thisform.pageframe1.page4.datebox1.value=dtoc(date()-1)
        '  thisform.pageframe1.page4.datebox1.refresh()
        '  mcensusdat=date()-1
        'Else
        mcensusdat = oCensus.DateTimePicker1.Value 'ctod(thisform.pageframe1.page4.datebox1.value)
        'End If

        '*--< Delete old census record for this date
        'oCensus.deferredupdatecount = oCensus.deferredupdatecount + 1
        'declare oCensus.deferredupdates[oCensus.deferredupdatecount]
        'oCensus.deferredupdates[oCensus.deferredupdatecount]="Delete census where ddate='"+dtoc(mcensusdat)+"'"
        Dim tq As String
        tq = "Delete census where ddate='" + mcensusdat.ToString.Trim + "'"
        StaysCalc_Cmd.CommandText = tq
        StaysCalc_Cmd.ExecuteNonQuery()
        '*--< Create record set
        'ostays = CreateObject("ADODB.Recordset")
        'ostays.activeconnection = oconnection


        ' 0. isnull(hasbedunit.location,'') as nowat, 
        ' 1. sum(case when stays.livunit_key=hasbed_key then 1 else 0 end) as p, 
        ' 2. sum(case when liv_unit.location='Therapeutic Leave' then 1 else 0 end) as t, 
        ' 3. sum(case when liv_unit.location='Hospital' then 1 else 0 end) as h, 
        ' 4. sum(case when liv_unit.location='Infirmary' then 1 else 0 end) as i, 
        ' 5. sum(case when stays.livunit_key<>hasbed_key then 1 else 0 end) as r, 
        ' 6. sum(case when stays.livunit_key=hasbed_key and clients.sex='Female' then 1 else 0 end) as ffp, 
        ' 7. sum(case when liv_unit.location='Therapeutic Leave' and clients.sex='Female' then 1 else 0 end) as fft, 
        ' 8. sum(case when liv_unit.location='Hospital' and clients.sex='Female' then 1 else 0 end) as ffh, 
        ' 9. sum(case when liv_unit.location='Infirmary' and clients.sex='Female' then 1 else 0 end) as ffi, 
        '10. sum(case when stays.livunit_key<>hasbed_key and clients.sex='Female' then 1 else 0 end) as ffr, 
        '11. sum(case when stays.livunit_key=hasbed_key and clients.sex='Male' then 1 else 0 end) as mmp, 
        '12. sum(case when liv_unit.location='Therapeutic Leave' and clients.sex='Male' then 1 else 0 end) as mmt, 
        '13. sum(case when liv_unit.location='Hospital' and clients.sex='Male' then 1 else 0 end) as mmh, 
        '14. sum(case when liv_unit.location='Infirmary' and clients.sex='Male' then 1 else 0 end) as mmi, 
        '15. sum(case when stays.livunit_key<>hasbed_key and clients.sex='Male' then 1 else 0 end) as mmr,
        '16. hasbed_key,
        '17. hasbedunit.beds,
        '18. hasbedunit.femalebeds,
        '19. hasbedunit.malebeds 


        tq = "select isnull(hasbedunit.location,'') as nowat, sum(case when stays.livunit_key=hasbed_key then 1 else 0 end) as p, sum(case when liv_unit.location='Therapeutic Leave' then 1 else 0 end) as t, sum(case when liv_unit.location="
        tq = tq + "'Hospital' then 1 else 0 end) as h, sum(case when liv_unit.location='Infirmary' then 1 else 0 end) as i, sum(case when stays.livunit_key<>hasbed_key then 1 else 0 end) as r, "
        tq = tq + "sum(case when stays.livunit_key=hasbed_key and clients.sex='Female' "
        tq = tq + "then 1 else 0 end) as ffp, sum(case when liv_unit.location='Therapeutic Leave' and clients.sex='Female' then 1 else 0 end) as fft, sum(case when liv_unit.location='Hospital' and clients.sex='Female' then 1 else 0 end) as ffh, "
        tq = tq + "sum(case when liv_unit.location='Infirmary' and clients.sex='Female' then 1 else 0 end) as ffi, sum(case when stays.livunit_key<>hasbed_key and clients.sex='Female' then 1 else 0 end) as ffr, "
        tq = tq + "sum(case when stays.livunit_key=hasbed_key and clients.sex='Male' then 1 else 0 end) as mmp, sum(case when liv_unit.location='Therapeutic Leave' and clients.sex='Male' then 1 else 0 end) as mmt, "
        tq = tq + "sum(case when liv_unit.location='Hospital' and clients.sex='Male' then 1 else 0 end) as mmh, sum(case when liv_unit.location='Infirmary' and clients.sex='Male' then 1 else 0 end) as mmi, "
        tq = tq + "sum(case when stays.livunit_key<>hasbed_key and clients.sex='Male' then 1 else 0 end) as mmr,hasbed_key,hasbedunit.beds,hasbedunit.femalebeds,hasbedunit.malebeds from stays "
        tq = tq + "left outer join liv_unit on stays.livunit_key=liv_unit.livunit_key left "
        tq = tq + "outer join liv_unit as hasbedunit on stays.hasbed_key=hasbedunit.livunit_key left outer join clients on stays.client_key=clients.client_key "
        tq = tq + "where ( (arrived<='" + mcensusdat.ToString.Trim + "') and (leftdate='01/01/1900' or leftdate>'" + mcensusdat.ToString.Trim + "') ) "
        tq = tq + "group by hasbedunit.location, hasbedunit.livunit_key, hasbedunit.beds, hasbedunit.femalebeds,hasbedunit.malebeds,stays.hasbed_key,hasbedunit.beds,hasbedunit.femalebeds,hasbedunit.malebeds"

        ' select 
        '   isnull(hasbedunit.location,'') as nowat, 

        '   sum(case when stays.livunit_key=hasbed_key then 1 else 0 end) 		 as p, 	=> population
        '   sum(case when liv_unit.location='Therapeutic Leave' then 1 else 0 end) as t,  => leave, theraputic
        '   sum(case when liv_unit.location='Hospital' then 1 else 0 end) 		 as h,  => hospital
        '   sum(case when liv_unit.location='Infirmary' then 1 else 0 end) 		 as i,  => infirmary
        '   sum(case when stays.livunit_key<>hasbed_key then 1 else 0 end) 		 as r,  => reserved JMT($@#$#@ NO!!!)

        '   sum(case when stays.livunit_key=hasbed_key          and clients.sex='Female' then 1 else 0 end) as ffp, 
        '   sum(case when liv_unit.location='Therapeutic Leave' and clients.sex='Female' then 1 else 0 end) as fft, 
        '   sum(case when liv_unit.location='Hospital'          and clients.sex='Female' then 1 else 0 end) as ffh, 
        '   sum(case when liv_unit.location='Infirmary'         and clients.sex='Female' then 1 else 0 end) as ffi, 
        '   sum(case when stays.livunit_key<>hasbed_key         and clients.sex='Female' then 1 else 0 end) as ffr,

        '   sum(case when stays.livunit_key=hasbed_key 		  and clients.sex='Male'   then 1 else 0 end) as mmp, 
        '   sum(case when liv_unit.location='Therapeutic Leave' and clients.sex='Male'   then 1 else 0 end) as mmt, 
        '   sum(case when liv_unit.location='Hospital' 		  and clients.sex='Male'   then 1 else 0 end) as mmh, 
        '   sum(case when liv_unit.location='Infirmary' 		  and clients.sex='Male'   then 1 else 0 end) as mmi, "
        '   sum(case when stays.livunit_key<>hasbed_key 		  and clients.sex='Male'   then 1 else 0 end) as mmr,

        '   hasbed_key,
        '   liv_unit.beds,
        '   liv_unit.femalebeds,
        '   liv_unit.malebeds 
        ' from stays 
        '			&& on census date, client is physically actually at
        '   left outer join liv_unit 				 on stays.livunit_key=liv_unit.livunit_key 
        '			&& client is normally at
        '   left outer join liv_unit as hasbedunit on stays.hasbed_key=hasbedunit.livunit_key 
        '         && what is sex of client?
        '   left outer join clients 				 on stays.client_key=clients.client_key 
        ' where arrived<='"+dtoc(mcensusdat)+"'   		=> arrived on or before census date
        '       and (leftdate='01/01/1900'           		=> and (haven't left yet
        '			or leftdate>'"+dtoc(mcensusdat)+"'") 	=>     or left after census date)
        ' group by hasbedunit.location, 
        '   hasbedunit.livunit_key, 
        '   hasbedunit.beds, 
        '   hasbedunit.femalebeds,
        '   hasbedunit.malebeds,
        '   stays.hasbed_key,
        '   liv_unit.beds,
        '   liv_unit.femalebeds,
        '   liv_unit.malebeds"

        StaysCalc_Cmd.CommandText = tq
        da_StaysCalc.SelectCommand = StaysCalc_Cmd
        Try
            da_StaysCalc.Fill(ds_StaysCalc, "stayscalc")
        Catch ex As Exception
            MsgBox("Error: Unable to select from Stays table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Stays")
        End Try
        Dim tots(20) As Integer '[21]
        Dim z As Integer
        For z = 0 To 20
            tots(z) = 0
        Next
        Dim a As Integer = 0

        'With thisform.pageframe1.page4.gsel1
        '.rowcount = 0
        If ds_StaysCalc.Tables(0).Rows.Count > 0 Then
            Dim rowStaysCalc As DataRow
            z = 0
            For Each rowStaysCalc In ds_StaysCalc.Tables(0).Rows 'Do While Not ostays.eof
                SameHasBedKey = rowStaysCalc("hasbed_key")

                beds = IIf(rowStaysCalc("beds").Equals(System.DBNull.Value), 0, rowStaysCalc("beds"))
                p1 = IIf(rowStaysCalc("p").Equals(System.DBNull.Value), 0, rowStaysCalc("p"))
                t1 = IIf(rowStaysCalc("t").Equals(System.DBNull.Value), 0, rowStaysCalc("t"))
                h1 = IIf(rowStaysCalc("h").Equals(System.DBNull.Value), 0, rowStaysCalc("h"))
                i1 = IIf(rowStaysCalc("i").Equals(System.DBNull.Value), 0, rowStaysCalc("i"))
                r1 = IIf(rowStaysCalc("r").Equals(System.DBNull.Value), 0, rowStaysCalc("r"))
                vac1 = Math.Max(0, beds - p1)
                fbeds = IIf(rowStaysCalc("femalebeds").Equals(System.DBNull.Value), 0, rowStaysCalc("femalebeds"))
                ffp1 = IIf(rowStaysCalc("ffp").Equals(System.DBNull.Value), 0, rowStaysCalc("ffp"))
                fft1 = IIf(rowStaysCalc("fft").Equals(System.DBNull.Value), 0, rowStaysCalc("fft"))
                ffh1 = IIf(rowStaysCalc("ffh").Equals(System.DBNull.Value), 0, rowStaysCalc("ffh"))
                ffi1 = IIf(rowStaysCalc("ffi").Equals(System.DBNull.Value), 0, rowStaysCalc("ffi"))
                ffr1 = IIf(rowStaysCalc("ffr").Equals(System.DBNull.Value), 0, rowStaysCalc("ffr"))
                femvac1 = Math.Max(0, fbeds - ffp1)
                mbeds = IIf(rowStaysCalc("malebeds").Equals(System.DBNull.Value), 0, rowStaysCalc("malebeds"))
                mmp1 = IIf(rowStaysCalc("mmp").Equals(System.DBNull.Value), 0, rowStaysCalc("mmp"))
                mmt1 = IIf(rowStaysCalc("mmt").Equals(System.DBNull.Value), 0, rowStaysCalc("mmt"))
                mmh1 = IIf(rowStaysCalc("mmh").Equals(System.DBNull.Value), 0, rowStaysCalc("mmh"))
                mmi1 = IIf(rowStaysCalc("mmi").Equals(System.DBNull.Value), 0, rowStaysCalc("mmi"))
                mmr1 = IIf(rowStaysCalc("mmr").Equals(System.DBNull.Value), 0, rowStaysCalc("mmr"))
                mvac1 = Math.Max(0, mbeds - mmp1)
                tots(0) = tots(0) + p1
                tots(1) = tots(1) + t1
                tots(2) = tots(2) + h1
                tots(3) = tots(3) + i1
                tots(4) = tots(4) + r1
                tots(5) = tots(5) + ffp1
                tots(6) = tots(6) + fft1
                tots(7) = tots(7) + ffh1
                tots(8) = tots(8) + ffi1
                tots(9) = tots(9) + ffr1
                tots(10) = tots(10) + mmp1
                tots(11) = tots(11) + mmt1
                tots(12) = tots(12) + mmh1
                tots(13) = tots(13) + mmi1
                tots(14) = tots(14) + mmr1
                tots(15) = tots(15) + beds
                tots(16) = tots(16) + fbeds
                tots(17) = tots(17) + mbeds
                vac = Math.Max(0, tots(16) - tots(1))
                femvac = Math.Max(0, tots(17) - tots(6))
                mvac = Math.Max(0, tots(18) - tots(11))

                gotcha = GetaKey("census")
                'oCensus.deferredupdatecount = oCensus.deferredupdatecount + 1
                'declare oCensus.deferredupdates[oCensus.deferredupdatecount]

                tq = "Insert census (livunit_key,ddate,beds,people,athome,athospital,atinfirmry,reserved,vacant,femalebeds,females,femhome,femhosp,feminfrm,femresrv,femvacant,malebeds,males,malehome,malehosp,maleinfrm,maleresrv,malevacant,census_key) values ("
                tq = tq + "'" + SameHasBedKey.ToString.Trim + "', '" + mcensusdat.ToString.Trim + "', '" + beds.ToString.Trim + "', '" + p1.ToString.Trim + "', '" + t1.ToString.Trim + "', '" + h1.ToString.Trim + "', '" + i1.ToString.Trim + "', '" + r1.ToString.Trim + "', '" + vac1.ToString.Trim + "', '" + fbeds.ToString.Trim
                tq = tq + "', '" + ffp1.ToString.Trim + "', '" + fft1.ToString.Trim + "', '" + ffh1.ToString.Trim + "', '" + ffi1.ToString.Trim + "', '" + ffr1.ToString.Trim + "', '" + femvac1.ToString.Trim + "', '" + mbeds.ToString.Trim + "', '" + mmp1.ToString.Trim + "', '" + mmt1.ToString.Trim
                tq = tq + "', '" + mmh1.ToString.Trim + "', '" + mmi1.ToString.Trim + "', '" + mmr1.ToString.Trim + "', '" + mvac1.ToString.Trim + "', '" + gotcha.ToString.Trim + "')"
                '  Insert 
                '     census (livunit_key, ddate, 
                '				beds, people, athome, athospital, atinfirmry, reserved, vacant, 
                '				femalebeds, females, femhome, femhosp,feminfrm, femresrv, femvacant, 
                '				malebeds, males, malehome, malehosp, maleinfrm, maleresrv, malevacant, 
                '				census_key) 
                '     values ( ltrim(samehasbedkey), dtoc(mcensusdat)
                '				 ltrim(str(beds)), ltrim(str(p1)), ltrim(str(t1)),ltrim(str(h1)),ltrim(str(i1)),ltrim(str(r1)),ltrim(str(vac1)),
                '				 ltrim(str(fbeds)), ltrim(str(ffp1)), ltrim(str(fft1)), ltrim(str(ffh1)), trim(str(ffi1)), ltrim(str(ffr1)), ltrim(str(femvac1)),
                '              ltrim(str(mbeds)), ltrim(str(mmp1)), ltrim(str(mmt1)), ltrim(str(mmh1)), ltrim(str(mmi1)), ltrim(str(mmr1)), ltrim(str(mvac1)), 
                '				 ltrim(str(gotcha))+"')"
                'oCensus.deferredupdates[oCensus.deferredupdatecount]=insertme
                StaysCalc_Cmd.CommandText = tq
                StaysCalc_Cmd.ExecuteNonQuery()
                a = a + 1

                'Not really what this block of code if for.  Looked in fox code and only found
                'censloc2 as a form proptery (array with 2 columns) but it is never populated.
                'Commenting out for the time being
                'went = ascan(oCensus.censloc2, LTrim(Str(ostays.fields("hasbed_key").value)))
                'If went > 0 Then
                '  wentrow = asubscript(oCensus.censloc2, went, 1)
                '  whereat=oCensus.censloc2[wentrow,1]
                'Else
                '  wentto = 0
                '  whereat = ""
                'End If
                heldkey = gotcha

                With oCensus
                    Try
                        .BindingContext(ds_Census.Tables(0)).EndCurrentEdit()
                        .BindingContext(ds_Census.Tables(0)).Position = .BindingContext(ds_Census.Tables(0)).Count - 1
                        .BindingContext(ds_Census.Tables(0)).AddNew()
                        .BindingContext(ds_Census.Tables(0)).Position = .BindingContext(ds_Census.Tables(0)).Count - 1
                        Dim NewRowDex As Integer = .BindingContext(ds_Census.Tables(0)).Position
                        'Dim z As Integer
                        For z = 0 To ds_Census.Tables(0).Columns.Count - 1
                            If ds_Census.Tables(0).Columns(z).DataType.Name = "String" Then
                                ds_Census.Tables(0).Rows(NewRowDex)(z) = ""
                            ElseIf ds_Census.Tables(0).Columns(z).DataType.Name = "Int32" Or _
                                   ds_Census.Tables(0).Columns(z).DataType.Name = "Double" Or _
                                   ds_Census.Tables(0).Columns(z).DataType.Name = "Single" Then
                                ds_Census.Tables(0).Rows(NewRowDex)(z) = 0
                            ElseIf ds_Census.Tables(0).Columns(z).DataType.Name = "Boolean" Then
                                ds_Census.Tables(0).Rows(NewRowDex)(z) = False
                            ElseIf ds_Census.Tables(0).Columns(z).DataType.Name = "DateTime" Then
                                ds_Census.Tables(0).Rows(NewRowDex)(z) = #1/1/1900#
                            Else
                                MsgBox("Unhandled datatype in Gsel Insert:  " + ds_Census.Tables(0).Columns(z).DataType.Name, MsgBoxStyle.Information + MsgBoxStyle.OkOnly, "Need to Add code to DataGrid1 Insert")
                            End If
                        Next
                        .GSel1.DataGrid.CurrentRowIndex = .BindingContext(ds_Census.Tables(0)).Count - 1
                        .GSel1.DataGrid.Refresh()
                        ds_Census.Tables("Census").Rows(.GSel1.DataGrid.CurrentRowIndex)(ds_Census.Tables(0).Columns.Count - 1) = GetaKey("Census")
                    Catch ex As Exception

                    End Try

                    ds_Census.Tables("Census").Rows(.GSel1.DataGrid.CurrentRowIndex)(0) = mcensusdat
                    ds_Census.Tables("Census").Rows(.GSel1.DataGrid.CurrentRowIndex)(1) = rowStaysCalc("nowat") 'ostays.fields("nowat").value
                    ds_Census.Tables("Census").Rows(.GSel1.DataGrid.CurrentRowIndex)(2) = beds.ToString.Trim
                    ds_Census.Tables("Census").Rows(.GSel1.DataGrid.CurrentRowIndex)(3) = mmp1.ToString.Trim
                    ds_Census.Tables("Census").Rows(.GSel1.DataGrid.CurrentRowIndex)(4) = ffp1.ToString.Trim
                    ds_Census.Tables("Census").Rows(.GSel1.DataGrid.CurrentRowIndex)(5) = p1.ToString.Trim
                    ds_Census.Tables("Census").Rows(.GSel1.DataGrid.CurrentRowIndex)(6) = vac1.ToString.Trim
                    ds_Census.Tables("Census").Rows(.GSel1.DataGrid.CurrentRowIndex)(7) = t1.ToString.Trim
                    ds_Census.Tables("Census").Rows(.GSel1.DataGrid.CurrentRowIndex)(8) = h1.ToString.Trim
                    ds_Census.Tables("Census").Rows(.GSel1.DataGrid.CurrentRowIndex)(9) = i1.ToString.Trim
                    ds_Census.Tables("Census").Rows(.GSel1.DataGrid.CurrentRowIndex)(10) = r1.ToString.Trim
                    ds_Census.Tables("Census").Rows(.GSel1.DataGrid.CurrentRowIndex)(11) = fbeds.ToString.Trim
                    ds_Census.Tables("Census").Rows(.GSel1.DataGrid.CurrentRowIndex)(12) = fft1.ToString.Trim
                    ds_Census.Tables("Census").Rows(.GSel1.DataGrid.CurrentRowIndex)(13) = ffh1.ToString.Trim
                    ds_Census.Tables("Census").Rows(.GSel1.DataGrid.CurrentRowIndex)(12) = ffi1.ToString.Trim
                    ds_Census.Tables("Census").Rows(.GSel1.DataGrid.CurrentRowIndex)(15) = ffr1.ToString.Trim
                    ds_Census.Tables("Census").Rows(.GSel1.DataGrid.CurrentRowIndex)(16) = femvac1.ToString.Trim
                    ds_Census.Tables("Census").Rows(.GSel1.DataGrid.CurrentRowIndex)(17) = mbeds.ToString.Trim
                    ds_Census.Tables("Census").Rows(.GSel1.DataGrid.CurrentRowIndex)(18) = mmt1.ToString.Trim
                    ds_Census.Tables("Census").Rows(.GSel1.DataGrid.CurrentRowIndex)(19) = mmh1.ToString.Trim
                    ds_Census.Tables("Census").Rows(.GSel1.DataGrid.CurrentRowIndex)(20) = mmi1.ToString.Trim
                    ds_Census.Tables("Census").Rows(.GSel1.DataGrid.CurrentRowIndex)(21) = mmr1.ToString.Trim
                    ds_Census.Tables("Census").Rows(.GSel1.DataGrid.CurrentRowIndex)(22) = mvac1.ToString.Trim
                    ds_Census.Tables("Census").Rows(.GSel1.DataGrid.CurrentRowIndex)(23) = gotcha
                    '.list.listindex = a
                    '.rowcount = .rowcount + 1
                    'ostays.movenext()
                End With 'oCensus
            Next 'ENDDO()     '&& do while not ostays.eof
            oCensus.GSel4.DataGrid.CurrentRowIndex = 0 '.list.listindex = 1
            heldkey = 0
        End If
        'ENDWITH 	&& with thisform.pageframe1.page4.gsel1


        'This does not make any sense!  We just looped until ostays.eof and there was no 
        'movefirst.  Placed a break point on gotcha=GetaKey("Census") in the EE code and the
        'break point was not hit. Commenting out for the time being
        'thisone = 0
        'If Not ostays.eof Then
        '    gotcha = GetaKey("census")
        '    oCensus.deferredupdatecount = oCensus.deferredupdatecount + 1
        '  declare oCensus.deferredupdates[oCensus.deferredupdatecount]

        '    insertme = "Insert census (livunit_key,ddate,beds,people,athome,athospital,atinfirmry,reserved,vacant,femalebeds,females,femhome,femhosp,feminfrm,femresrv,femvacant,malebeds,males,malehome,malehosp,maleinfrm,maleresrv,malevacant,census_key) values ("
        '  insertme=insertme+"'"+ltrim(str(thisone))+"', '"+dtoc(mcensusdat)+"', '"+ltrim(str(tots[16]))+"', '"+ltrim(str(tots[1]))+"', '"+ltrim(str(tots[2]))+"', '"+ltrim(str(tots[3]))+"', '"+ltrim(str(tots[4]))+"', '"+ltrim(str(tots[5]))+"', '"+ltrim(str(vac))
        '  insertme=insertme+"', '"+ltrim(str(tots[17]))+"', '"+ltrim(str(tots[6]))+"', '"+ltrim(str(tots[7]))+"', '"+ltrim(str(tots[8]))+"', '"+ltrim(str(tots[9]))+"', '"+ltrim(str(tots[10]))+"', '"+ltrim(str(femvac))+"', '"+ltrim(str(tots[18]))
        '  insertme=insertme+"', '"+ltrim(str(tots[11]))+"', '"+ltrim(str(tots[12]))+"', '"+ltrim(str(tots[13]))+"', '"+ltrim(str(tots[14]))+"', '"+ltrim(str(tots[15]))+"', '"+ltrim(str(mvac))+"', '"+ltrim(str(gotcha))+"')"

        '    '  Insert 
        '    '  	census (livunit_key, ddate,
        '    '  			beds, people, athome, athospital, atinfirmry, reserved, vacant,
        '    '  			femalebeds, females, femhome, femhosp, feminfrm, femresrv, femvacant,
        '    '  			malebeds, males, malehome, malehosp, maleinfrm, maleresrv, malevacant,
        '    '  			census_key) 
        '    '  	values (ltrim(str(thisone)), dtoc(mcensusdat), 
        '    '  			ltrim(str(tots[16])), ltrim(str(tots[1])), ltrim(str(tots[2])), ltrim(str(tots[3])), ltrim(str(tots[4])), ltrim(str(tots[5])), ltrim(str(vac)),
        '    '  			ltrim(str(tots[17])), ltrim(str(tots[6])), ltrim(str(tots[7])), ltrim(str(tots[8])), ltrim(str(tots[9])), ltrim(str(tots[10])), ltrim(str(femvac)),
        '    '  			ltrim(str(tots[18])), ltrim(str(tots[11])), ltrim(str(tots[12])), ltrim(str(tots[13])), ltrim(str(tots[14])), ltrim(str(tots[15])), ltrim(str(mvac)), 
        '    '  			ltrim(str(gotcha))

        '  oCensus.deferredupdates[oCensus.deferredupdatecount]=insertme
        '    With thisform.pageframe1.page4.gsel1
        '        a = a + 1
        '        .heldkey = gotcha
        '    dimension .dataray[a,24]
        '    .dataray[a,1]=mcensusdat
        '    .dataray[a,2]="{Total}"
        '    .dataray[a,3]=ltrim(str(tots[16]))
        '    .dataray[a,4]=ltrim(str(tots[6]))
        '    .dataray[a,5]=ltrim(str(tots[11]))
        '    .dataray[a,6]=ltrim(str(tots[1]))
        '    .dataray[a,7]=ltrim(str(vac))
        '    .dataray[a,8]=ltrim(str(tots[2]))
        '    .dataray[a,9]=ltrim(str(tots[3]))
        '    .dataray[a,10]=ltrim(str(tots[4]))
        '    .dataray[a,11]=ltrim(str(tots[5]))
        '    .dataray[a,12]=ltrim(str(tots[17]))
        '    .dataray[a,13]=ltrim(str(tots[7]))
        '    .dataray[a,14]=ltrim(str(tots[8]))
        '    .dataray[a,15]=ltrim(str(tots[9]))
        '    .dataray[a,16]=ltrim(str(tots[10]))
        '    .dataray[a,17]=ltrim(str(femvac))
        '    .dataray[a,18]=ltrim(str(tots[18]))
        '    .dataray[a,19]=ltrim(str(tots[12]))
        '    .dataray[a,20]=ltrim(str(tots[13]))
        '    .dataray[a,21]=ltrim(str(tots[14]))
        '    .dataray[a,22]=ltrim(str(tots[15]))
        '    .dataray[a,23]=ltrim(str(mvac))
        '    .dataray[a,24]=gotcha
        '        .list.listindex = a
        '*.postedits(.t.)
        '        .rowcount = .rowcount + 1
        '        .defersave(Val(dtos(mcensusdat)))
        '        .list.listindex = 1
        '        .heldkey = 0
        '        .list.requery()
        '        .list.refresh()
        '    .hascustom=.f.
        '    .hasdelete=.f.
        '    .hasinsert=.f.
        '    .hasedit=.f.
        '    .hasoptions=.f.
        '    .hasdone=.f.
        '    .hasselect=.f.
        '        endwith()
        'endif
        'ostays.close()
        'ostays = ""
        'do dropconn


    End Sub 'ActionOnButton8_Click

    Friend Sub ActionOn_Button9_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

    End Sub 'ActionOnButton9_Click

    Friend Sub ActionOn_ComboBox2_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        Load_Stays2_Data()
        '*!* Screen:Census  Object:Combol of Page3  Proc:InteractiveChange
        'With thisform.pageframe1.page3
        'clikey=.combo1.Listindex &&ascan(allclient,.combo1.displayvalue)
        '      If clikey > 0 Then
        '  gotcli=clikey &&asubscript(allclient,clikey,1)
        '  who=allclient[gotcli,1]
        '  whokey=allclient[gotcli,2]
        '      Else
        '          gotcli = 0
        '          who = ""
        '          whokey = 0
        '      End If
        '.gsel1.foreignkeyvalue[1]=allclient[thisform.pageframe1.page3.combo1.listindex,2]
        '      .gsel1.query = "select arrived,isnull(nowat.location,'') as nowat,leftdate,isnull(wentto.location,'') as wentto,isnull(hasbed.location,'') as hasbed,hasbed_key,wentto_key,stays.livunit_key,chargeable, "
        '      .gsel1.query = .gsel1.query + "stays.fname, stays.lname, stays.mname, clients.fname, clients.lname, clients.mname, "
        '      .gsel1.query = .gsel1.query + "stay_key from stays left outer join clients on "
        '      .gsel1.query = .gsel1.query + "stays.client_key=clients.client_key left outer join liv_unit as nowat on stays.livunit_key=nowat.livunit_key left outer join liv_unit as hasbed on stays.hasbed_key=hasbed.livunit_key left outer join liv_unit as wentto on "
        '      .gsel1.query = .gsel1.query + "stays.wentto_key=wentto.livunit_key where stays.client_key='" + LTrim(Str(whokey)) + "' order by arrived desc"
        '      .gsel1.dataload()
        '    For z = 1 To alen(thisform.insrec, 1)
        'if z=1 and ""=trim(thisform.insrec[z,2])
        '  exit
        '        End If
        'wantthisone=.f.
        '        If clikey > 0 Then
        '  if whokey=thisform.insrec[z,10]
        '    wantthisone=.t.
        '            End If
        '        Else
        '  wantthisone=.t.
        '        End If
        '        If wantthisone Then
        '  declare .gsel1.dataray[alen(.gsel1.dataray,1)+1,alen(.gsel1.dataray,2)]
        '  .gsel1.dataray[alen(.gsel1.dataray,1),1]=thisform.insrec[z,3]
        '  .gsel1.dataray[alen(.gsel1.dataray,1),2]=thisform.insrec[z,5]
        '  .gsel1.dataray[alen(.gsel1.dataray,1),3]=thisform.insrec[z,4]
        '  .gsel1.dataray[alen(.gsel1.dataray,1),4]=thisform.insrec[z,19]
        '  .gsel1.dataray[alen(.gsel1.dataray,1),5]=thisform.insrec[z,20]
        '  .gsel1.dataray[alen(.gsel1.dataray,1),6]=thisform.insrec[z,7]
        '  .gsel1.dataray[alen(.gsel1.dataray,1),7]=thisform.insrec[z,8]
        '  .gsel1.dataray[alen(.gsel1.dataray,1),8]=thisform.insrec[z,9]
        '  .gsel1.dataray[alen(.gsel1.dataray,1),9]=thisform.insrec[z,6]
        '  .gsel1.dataray[alen(.gsel1.dataray,1),10]=thisform.insrec[z,12]
        '  .gsel1.dataray[alen(.gsel1.dataray,1),11]=thisform.insrec[z,13]
        '  .gsel1.dataray[alen(.gsel1.dataray,1),12]=thisform.insrec[z,14]
        '  .gsel1.dataray[alen(.gsel1.dataray,1),13]=thisform.insrec[z,15]
        '  .gsel1.dataray[alen(.gsel1.dataray,1),14]=thisform.insrec[z,16]
        '  .gsel1.dataray[alen(.gsel1.dataray,1),15]=thisform.insrec[z,17]
        '  .gsel1.dataray[alen(.gsel1.dataray,1),16]=thisform.insrec[z,18]
        '        End If
        '    Next
        '    For z = 1 To alen(thisform.modirec, 1)
        'if z=1 and ""=trim(thisform.modirec[z,2])
        '  exit
        '        End If
        '        For y = 1 To alen(.gsel1.dataray, 1)
        '  if .gsel1.dataray[y,alen(.gsel1.dataray,2)]=thisform.modirec[z,18]
        '    .gsel1.dataray[y,1]=thisform.modirec[z,3]
        '    .gsel1.dataray[y,2]=thisform.modirec[z,5]
        '    .gsel1.dataray[y,3]=thisform.modirec[z,4]
        '    .gsel1.dataray[y,4]=thisform.modirec[z,19]
        '    .gsel1.dataray[y,5]=thisform.modirec[z,20]
        '    .gsel1.dataray[y,6]=thisform.modirec[z,7]
        '    .gsel1.dataray[y,7]=thisform.modirec[z,8]
        '    .gsel1.dataray[y,8]=thisform.modirec[z,9]
        '    .gsel1.dataray[y,9]=thisform.modirec[z,6]
        '    .gsel1.dataray[y,10]=thisform.modirec[z,12]
        '    .gsel1.dataray[y,11]=thisform.modirec[z,13]
        '    .gsel1.dataray[y,12]=thisform.modirec[z,14]
        '    .gsel1.dataray[y,13]=thisform.modirec[z,15]
        '    .gsel1.dataray[y,14]=thisform.modirec[z,16]
        '    .gsel1.dataray[y,15]=thisform.modirec[z,17]
        '    .gsel1.dataray[y,16]=thisform.modirec[z,18]
        '    exit
        '            End If
        '        Next
        '    Next
        '    For z = 1 To alen(thisform.delrec, 1)
        'if z=1 and thisform.delrec[z]=-9999
        '  exit
        '        End If
        '        For y = alen(.gsel1.dataray, 1) To 1 Step -1
        '  if .gsel1.dataray[y,alen(.gsel1.dataray,2)]=thisform.delrec[z]
        '                adel(.gsel1.dataray, y)
        '    declare .gsel1.dataray[alen(.gsel1.dataray,1)-1,alen(.gsel1.dataray,2)]
        '            End If
        '        Next
        '    Next
        '    asort(.gsel1.dataray, 1, -1, 1)
        '    .gsel1.list.requery()
        '    .gsel1.refresh()
        '    endwith()
        '*!* Last update: 2003-11-18
        '*!* select 
        '*!*	[1]	arrived, 
        '*!*	[2]	isnull(nowat.location,'') as nowat, 
        '*!*	[3]	leftdate, 
        '*!*	[4]	isnull(wentto.location,'') as wentto, 
        '*!*	[5]	isnull(hasbed.location,'') as hasbed, 
        '*!*	[6]	hasbed_key, 
        '*!*	[7]	wentto_key, 
        '*!*	[8]	stays.livunit_key, 
        '*!*	[9]	chargeable				* needed for inserts, default to true
        '*!*[10] stays.fname 
        '*!*[11] stays.lname 
        '*!*[12] stays.mname 
        '*!*[13] clients.fname 
        '*!*[14] clients.lname 
        '*!*[15] clients.mname 
        '*!*[Last] stay_key 
        '*!* from 
        '*!*		stays 
        '*!*			left outer join clients on stays.client_key=clients.client_key 
        '*!*			left outer join liv_unit as nowat on stays.livunit_key=nowat.livunit_key 
        '*!*			left outer join liv_unit as hasbed on stays.hasbed_key=hasbed.livunit_key 
        '*!*			left outer join liv_unit as wentto on stays.wentto_key=wentto.livunit_key 
        '*!*	where 
        '*!*		stays.client_key=ltrim(str(whokey)) 
        '*!*	order by 
        '*!*		arrived desc

    End Sub 'ActionOnComboBox2_SelectedIndexChanged

End Class
