Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection
Public Class cusBehaviorAttend

    Friend WithEvents oMainForm As PPSDotNet.Form1
    Private oAttend As cntAttend

    Friend Structure struGroups
        Friend GroupTitle As String
        Friend GroupKey As Integer
    End Structure

    'Data Adapters
    Friend daGroup As New OdbcDataAdapter

    'Data Sets
    Friend dsGroup As New DataSet

    'Connections
    Private GroupConnection As New OdbcConnection(strconn)

    'ODBC Commands
    Private GroupInsertCmd As OdbcCommand
    Private GroupUpdateCommand As OdbcCommand
    Private GroupDeleteCommand As OdbcCommand
    Private GroupCmd As OdbcCommand

    'ODBC Transactions
    Private GroupTrans As OdbcTransaction

    'Transaction Flags
    Friend GroupTransCommitted As Boolean

    Private CanInsertGroups As Boolean
    Private CanEditGroups As Boolean
    Private CanDeleteGroups As Boolean
    Private LoadingForm As Boolean = True
    Private GroupRay(0) As struGroups
    Private GroupTable As New DataTable

    Friend Sub ActionOnAttend_Load(ByRef oCtrl As cntAttend, ByRef oForm As PPSDotNet.Form1)

        oAttend = oCtrl
        oMainForm = oForm

        If LoadingForm Then
            LoadingForm = False

            ' Bind the various container controls 
            ' to procedures of this class
            '------------------------------------
            PerformLogicBindings()

            LoadGroupCombo()
            LoadGroupData()
            FormatContainer()

        Else

            StartGroupTransaction()

        End If

    End Sub 'ActionOnAttend_Load

    Private Sub FormatContainer()
        With oAttend
            .Visible = False
            GroupTransCommitted = True

            .DateTimePicker1.Value = Now()
            .DateTimePicker2.Value = Now()
            .DateTimePicker3.Value = Now()
            .DateTimePicker4.Value = Now()
            .NumericUpDown1.Value = 0

            'Fetch necessary data
            '--------------------
            .DataGrid1.DataSource = dsGroup
            .DataGrid1.DataMember = "Group"

            'Set up datagrid 1
            '  0. clifullname
            '  1. clientno
            '  2. timeslip.timeslip_key (as logical)
            '  3. timeslip.units
            '  4. timeslip.timeslip_key
            '  5. right(trim(timeslip.status),6)
            '  6. enroll.client_key
            '  7. servobj.servobj_key
            '  8. ENROLL.RESP_KEY, 
            '  9. ENROLL.BILUNITCOST, 
            ' 10. ENROLL.BILUNITMSUR, 
            ' 11. ENROLL.BILPROCMODI, 
            ' 12. ENROLL.BILPROCKEY, 
            ' 13. ENROLL.ENROLL_KEY
            ' 14. ENROLL.BILPROCEDU
            ' 14. ENROLL.BILPRODUCT

            Dim ts1 As New DataGridTableStyle
            ts1.PreferredRowHeight = 30
            ts1.MappingName = "Group"
            Dim myDataCol3 As New DataGridTextBoxColumn
            With ts1.GridColumnStyles
                ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(0)
                    .HeaderText = "Person"
                    .MappingName = "clifullname"
                    .ReadOnly = True
                    .Width = 0.4 * oAttend.DataGrid1.Width '50 '.DataGrid1.Width
                    .NullText = String.Empty
                End With
                ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(1)
                    .HeaderText = "ID#"
                    .MappingName = "Clientno"
                    .ReadOnly = True
                    .Width = 0.3 * oAttend.DataGrid1.Width '50 '.DataGrid1.Width
                    .NullText = String.Empty
                End With
                ts1.GridColumnStyles.Add(New ClickableBooleanColumn)
                With .Item(2)
                    .HeaderText = "Present"
                    .MappingName = "timeslip_key"
                    .Width = 0.1 * oAttend.DataGrid1.Width '50 '.DataGrid1.Width
                    .NullText = String.Empty
                End With
                ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(3)
                    .HeaderText = "Units"
                    .MappingName = "units"
                    .Width = 0.17 * oAttend.DataGrid1.Width '50 '.DataGrid1.Width
                    .NullText = String.Empty
                End With
                ts1.GridColumnStyles.Add(myDataCol3)
                oAttend.DataGrid1.TableStyles.Add(ts1)
            End With
            .DataGrid1.CaptionVisible = False

            LoadingForm = False

        End With 'oAttend

    End Sub

    Private Sub LoadGroupCombo()

        Dim tq As String = "select title, groupat_key from group_attend order by title"
        Dim oConnection As New OdbcConnection(strconn)
        Try
            oConnection.Open()
            oCmd = oConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Dim daRays As New OdbcDataAdapter
        Dim dsRays As New DataSet
        Try
            oCmd.CommandText = tq
            daRays.SelectCommand = oCmd
            daRays.Fill(dsRays, "grouptitles")
        Catch ex As Exception
            MsgBox("Error: Unable to access table Group_Attend " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Load Group Names")
        End Try
        Dim z As Integer = 0
        If dsRays.Tables(0).Rows.Count > 0 Then
            Dim rowRay As DataRow
            ReDim GroupRay(dsRays.Tables(0).Rows.Count - 1)
            For Each rowRay In dsRays.Tables(0).Rows
                GroupRay(z).GroupTitle = rowRay("title").trim
                GroupRay(z).GroupKey = rowRay("groupat_key")
                z = z + 1
            Next
        End If
        Dim r As Integer
        GroupTable.Columns.Add("GroupName")
        GroupTable.Columns.Add("GroupKey")
        For r = 0 To GroupRay.GetUpperBound(0)
            GroupTable.Rows.Add(New Object() {GroupRay(r).GroupTitle, GroupRay(r).GroupKey})
        Next

        With oAttend
            .Combo1.DataSource = GroupTable
            .Combo1.DisplayMember = "GroupName"
            .Combo1.ValueMember = "GroupKey"

            If GroupRay.GetUpperBound(0) > 0 Then
                .Combo1.SelectedIndex = 0
            End If

        End With 'oAttend
    End Sub 'LoadGroupCombo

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

        Dim qray As String = ""
        '  0. clifullname
        '  1. clientno
        '  2. timeslip.timeslip_key (as logical)
        '  3. timeslip.units
        '  4. timeslip.timeslip_key
        '  5. right(trim(timeslip.status),6)
        '  6. enroll.client_key
        '  7. servobj.servobj_key
        '  8. ENROLL.RESP_KEY, 
        '  9. ENROLL.BILUNITCOST, 
        ' 10. ENROLL.BILUNITMSUR, 
        ' 11. ENROLL.BILPROCMODI, 
        ' 12. ENROLL.BILPROCKEY, 
        ' 13. ENROLL.ENROLL_KEY
        ' 14. ENROLL.BILPROCEDU
        ' 14. ENROLL.BILPRODUCT
        qray = "select rtrim(clients.lname)+', '+rtrim(rtrim(clients.fname)+' '+clients.mname) as clifullname ,"
        qray = qray + " clientno,  ISNULL((SELECT TOP 1 TIMESLIP_KEY FROM TODOLISTTIMESLIP "
        qray = qray + " WHERE TODOLISTTIMESLIP.ENROLL_KEY=ENROLL.ENROLL_KEY AND TODOLISTTIMESLIP.COVERSTHRU='" + oAttend.DateTimePicker1.Value.ToString + "' ),0) AS SLIPTHERE, "
        qray = qray + " isnull((SELECT TOP 1 UNITS FROM TODOLISTTIMESLIP "
        qray = qray + " WHERE TODOLISTTIMESLIP.ENROLL_KEY=ENROLL.ENROLL_KEY AND TODOLISTTIMESLIP.COVERSTHRU='" + oAttend.DateTimePicker1.Value.ToString + "' ),0) AS SLIPUNITS, "
        qray = qray + " ISNULL((SELECT TOP 1 TIMESLIP_KEY FROM TODOLISTTIMESLIP "
        qray = qray + " WHERE TODOLISTTIMESLIP.ENROLL_KEY=ENROLL.ENROLL_KEY AND TODOLISTTIMESLIP.COVERSTHRU='" + oAttend.DateTimePicker1.Value.ToString + "' ),0) AS SLIP_KEY, "
        qray = qray + " ISNULL((SELECT TOP 1 TS_STATUS FROM TODOLISTTIMESLIP "
        qray = qray + " WHERE TODOLISTTIMESLIP.ENROLL_KEY=ENROLL.ENROLL_KEY AND TODOLISTTIMESLIP.COVERSTHRU='" + oAttend.DateTimePicker1.Value.ToString + "' ),'') AS SLIPSEALED, ENROLL.CLIENT_KEY, "
        qray = qray + " ISNULL((SELECT TOP 1 SERVOBJ_KEY FROM SERVOBJ "
        qray = qray + " WHERE SERVOBJ.ENROLL_KEY=ENROLL.ENROLL_KEY),0) AS SERVOBJ_KEY, "
        qray = qray + " ENROLL.RESP_KEY, ENROLL.BILUNITCOST, ENROLL.BILUNITMSUR, ENROLL.BILPROCMODI, ENROLL.BILPROCKEY, ENROLL.ENROLL_KEY, ENROLL.BILPROCEDU, ENROLL.BILPRODUCT"
        qray = qray + " FROM ENROLL JOIN CLIENTS ON CLIENTS.CLIENT_KEY=ENROLL.CLIENT_KEY WHERE ENROLL.GROUPAT_KEY='" + GroupRay(IIf(oAttend.Combo1.SelectedIndex >= 0, oAttend.Combo1.SelectedIndex, 0)).GroupKey.ToString.Trim + "' AND ENROLL.ENDD>='" + oAttend.DateTimePicker1.Value.ToString
        qray = qray + "' AND ENROLL.START<='" + oAttend.DateTimePicker1.Value.ToString + "'" + " ORDER BY CLIENTS.LNAME, CLIENTS.FNAME, CLIENTS.MNAME, CLIENTS.CLIENTNO, ENROLL.ENDD "
        Try
            GroupCmd.CommandText = qray
            daGroup.SelectCommand = GroupCmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daGroup)

            daGroup.Fill(dsGroup, "Group")
            Try
                daGroup.InsertCommand = cb.GetInsertCommand()
            Catch ex As Exception
                MsgBox("Unable to create Insert Command for Group")
            End Try
            Try
                daGroup.UpdateCommand = cb.GetUpdateCommand()
            Catch ex As Exception
                MsgBox("Unable to create Update Command for Groups", MsgBoxStyle.OkOnly)
                'tq = "UPDATE GROUP_ATTEND SET TITLE=?, SUBTITLE=?, PROGLOC=?, START=?, ENDD=?, PROV_KEY=?, RESP_KEY=?, RU=?, REASCOMP=?, STATUS=?, ENROLTYPE=?, NOTES=?, BILAPPROVED=?, BILDOLLARALLOC=?, BILDOLLARAPPRVD=?, BILUNITCOST=?, BILUNITMSUR=?, BILFREQ=?, BILFUNDSRC=?, BILPROCEDU=?, BILPRODUCT=?, BILPROCMODI=?, BILPROCKEY=? "
                'tq = tq + "WHERE  GROUPAT_KEY=?"
                'daGroup.UpdateCommand = New OdbcCommand(tq, GroupConnection)
                '' 0. TITLE, 
                'daGroup.UpdateCommand.Parameters.Add("@TITLE", OdbcType.Char)
                'daGroup.UpdateCommand.Parameters(0).SourceColumn = "TITLE"
                '' 1. SUBTITLE, 
                'daGroup.UpdateCommand.Parameters.Add("@SUBTITLE", OdbcType.Char)
                'daGroup.UpdateCommand.Parameters(1).SourceColumn = "SUBTITLE"
                '' 2. PROGLOC, 
                'daGroup.UpdateCommand.Parameters.Add("@PROGLOC", OdbcType.Char)
                'daGroup.UpdateCommand.Parameters(2).SourceColumn = "PROGLOC"
                '' 3. START, 
                'daGroup.UpdateCommand.Parameters.Add("@START", OdbcType.DateTime)
                'daGroup.UpdateCommand.Parameters(3).SourceColumn = "START"
                '' 4. ENDD, 
                'daGroup.UpdateCommand.Parameters.Add("@ENDD", OdbcType.DateTime)
                'daGroup.UpdateCommand.Parameters(4).SourceColumn = "ENDD"
                '' 5. PROV_KEY, 
                'daGroup.UpdateCommand.Parameters.Add("@PROV_KEY", OdbcType.Int)
                'daGroup.UpdateCommand.Parameters(5).SourceColumn = "PROV_KEY"
                '' 6. RESP_KEY, 
                'daGroup.UpdateCommand.Parameters.Add("@RESP_KEY", OdbcType.Int)
                'daGroup.UpdateCommand.Parameters(6).SourceColumn = "RESP_KEY"
                ''10. RU, 
                'daGroup.UpdateCommand.Parameters.Add("@RU", OdbcType.Char)
                'daGroup.UpdateCommand.Parameters(7).SourceColumn = "RU"
                ''11. REASCOMP, 
                'daGroup.UpdateCommand.Parameters.Add("@REASCOMP", OdbcType.Char)
                'daGroup.UpdateCommand.Parameters(8).SourceColumn = "REASCOMP"
                ''12. STATUS, 
                'daGroup.UpdateCommand.Parameters.Add("@STATUS", OdbcType.Char)
                'daGroup.UpdateCommand.Parameters(9).SourceColumn = "STATUS"
                ''13. ENROLTYPE, 
                'daGroup.UpdateCommand.Parameters.Add("@ENROLTYPE", OdbcType.Char)
                'daGroup.UpdateCommand.Parameters(10).SourceColumn = "ENROLTYPE"
                ''14. NOTES, 
                'daGroup.UpdateCommand.Parameters.Add("@NOTES", OdbcType.Char)
                'daGroup.UpdateCommand.Parameters(11).SourceColumn = "NOTES"
                ''15. BILAPPROVED, 
                'daGroup.UpdateCommand.Parameters.Add("@BILAPPROVED", OdbcType.Bit)
                'daGroup.UpdateCommand.Parameters(12).SourceColumn = "BILAPPROVED"
                ''16. BILDOLLARALLOC, 
                'daGroup.UpdateCommand.Parameters.Add("@BILDOLLARALLOC", OdbcType.Decimal)
                'daGroup.UpdateCommand.Parameters(13).SourceColumn = "BILDOLLARALLOC"
                ''17. BILDOLLARAPPRVD, 
                'daGroup.UpdateCommand.Parameters.Add("@BILDOLLARAPPRVD", OdbcType.Decimal)
                'daGroup.UpdateCommand.Parameters(14).SourceColumn = "BILDOLLARAPPRVD"
                ''18. BILUNITCOST, 
                'daGroup.UpdateCommand.Parameters.Add("@BILUNITCOST", OdbcType.Decimal)
                'daGroup.UpdateCommand.Parameters(15).SourceColumn = "BILUNITCOST"
                ''19. BILUNITMSUR, 
                'daGroup.UpdateCommand.Parameters.Add("@BILUNITMSUR", OdbcType.Char)
                'daGroup.UpdateCommand.Parameters(16).SourceColumn = "BILUNITMSUR"
                ''20. BILFREQ, 
                'daGroup.UpdateCommand.Parameters.Add("@BILFREQ", OdbcType.Char)
                'daGroup.UpdateCommand.Parameters(17).SourceColumn = "BILFREQ"
                ''21. BILFUNDSRC, 
                'daGroup.UpdateCommand.Parameters.Add("@BILFUNDSRC", OdbcType.Char)
                'daGroup.UpdateCommand.Parameters(18).SourceColumn = "BILFUNDSRC"
                ''22. BILPROCEDU,
                'daGroup.UpdateCommand.Parameters.Add("@BILPROCEDU", OdbcType.Char)
                'daGroup.UpdateCommand.Parameters(19).SourceColumn = "BILPROCEDU"
                ''23. BILPRODUCT, 
                'daGroup.UpdateCommand.Parameters.Add("@BILPRODUCT", OdbcType.Char)
                'daGroup.UpdateCommand.Parameters(20).SourceColumn = "BILPRODUCT"
                ''24. BILPROCMODI, 
                'daGroup.UpdateCommand.Parameters.Add("@BILPROCMODI", OdbcType.Char)
                'daGroup.UpdateCommand.Parameters(21).SourceColumn = "BILPROCMODI"
                ''25. BILPROCKEY, 
                'daGroup.UpdateCommand.Parameters.Add("@BILPROCKEY", OdbcType.Int)
                'daGroup.UpdateCommand.Parameters(22).SourceColumn = "BILPROCKEY"
                ''26. GROUPAT_KEY
                'daGroup.UpdateCommand.Parameters.Add("@GROUPAT_KEY", OdbcType.Int)
                'daGroup.UpdateCommand.Parameters(23).SourceColumn = "GROUPAT_KEY"
                'daGroup.UpdateCommand.Transaction = daGroup.InsertCommand.Transaction
            End Try
            Try
                daGroup.DeleteCommand = cb.GetDeleteCommand()
            Catch ex As Exception
                MsgBox("Unable to create Delete Command for Groups", MsgBoxStyle.OkOnly)
                'daGroup.DeleteCommand = New OdbcCommand("DELETE GROUP_ATTEND WHERE GROUPAT_KEY = ?", GroupConnection)
                'daGroup.DeleteCommand.Parameters.Add("@GROUPAT_KEY", OdbcType.Int)
                'daGroup.DeleteCommand.Parameters(0).Value = "GROUPAT_KEY"
                'daGroup.DeleteCommand.Transaction = daGroup.InsertCommand.Transaction
            End Try
        Catch ex As Exception
            MsgBox("Error: Unable to access Enroll table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Enroll")
        End Try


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
    Private Sub PerformLogicBindings()
        With oAttend
            AddHandler .Combo1.SelectedIndexChanged, AddressOf ActionOn_Combo1_SelectedIndexChanged
            AddHandler .DateTimePicker1.ValueChanged, AddressOf ActionOn_DateTimePicker1_ValueChanged
            AddHandler .DateTimePicker1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .DateTimePicker2.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .DateTimePicker3.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .DateTimePicker4.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .DataGrid1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .NumericUpDown1.GotFocus, AddressOf ActionDisableSpellChkr

        End With 'oAttend
    End Sub

    Friend Sub ActionDisableSpellChkr(ByVal sender As Object, ByVal e As System.EventArgs)

        oAttend.btnSpellChkr.Enabled = False

    End Sub 'ActionDisableSpellChkr

    Friend Sub ActionOn_Combo1_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        'Me.BindingContext(dsGroup.Tables("Group")).EndCurrentEdit()
        'daGroup.Update(dsGroup.Tables("Group"))
        If Not LoadingForm Then
            dsGroup.Clear()
            LoadGroupData()
        End If

    End Sub 'ActionOnCombo1_SelectedIndexChanged

    Friend Sub ActionOn_DateTimePicker1_ValueChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        'Me.BindingContext(dsGroup.Tables("Group")).EndCurrentEdit()
        'daGroup.Update(dsGroup.Tables("Group"))
        If Not LoadingForm Then
            dsGroup.Clear()
            LoadGroupData()
        End If

    End Sub 'ActionOnDateTimePicker1_ValueChanged

End Class
