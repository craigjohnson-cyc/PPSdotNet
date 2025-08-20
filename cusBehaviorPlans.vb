Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection
Public Class cusBehaviorPlans

    Friend WithEvents oMainForm As PPSDotNet.Form1
    Private oPlans As cntPlans

    'Data Adapters
    Friend daPlans As New OdbcDataAdapter
    Friend daServObj As New OdbcDataAdapter

    'Data Sets
    Friend dsPlans As New DataSet
    Friend dsServObj As New DataSet

    'Connections
    Private PlansConnection As New OdbcConnection(strconn)
    Private ServObjConnection As New OdbcConnection(strconn)

    'ODBC Commands
    Private PlansCmd As OdbcCommand
    Private ServObjCmd As OdbcCommand
    Private PlansInsertCmd As OdbcCommand
    Private PlansUpdateCommand As OdbcCommand
    Private PlansDeleteCommand As OdbcCommand
    Private ServObjInsertCommand As OdbcCommand
    Private ServObjUpdateCommand As OdbcCommand
    Private ServObjDeleteCommand As OdbcCommand

    'ODBC Transactions
    Dim PlansTrans As OdbcTransaction
    Dim ServObjTrans As OdbcTransaction

    'Transaction Flags
    Private ServObjTransCommitted As Boolean
    Private PlansTransCommitted As Boolean


    Friend ClearingServObj As Boolean = False
    Friend formcap As String
    Friend AllStaffTable As New DataTable
    Friend AllDiscTable As New DataTable
    Friend AllAssessTable As New DataTable
    Friend inedit As Boolean
    Friend FreqRay(0), MonDays(0)
    Friend CurDateWas As Date
    Friend DeferredUpdateCount As Integer = 0
    Friend deferredupdates(0)

    Private nCurrentCli As Integer = -9

    Friend Sub ActionOnPlans_Load(ByRef oCtrl As cntPlans, ByRef oForm As PPSDotNet.Form1)

        oPlans = oCtrl
        oMainForm = oForm

        CurDateWas = #1/1/1900#


        ServObjTransCommitted = True
        PlansTransCommitted = True

        If openclikey <> nCurrentCli Then
            If nCurrentCli = -9 Then
                ' Bind the various container controls 
                ' to procedures of this class
                '------------------------------------
                PerformLogicBindings()

                LoadPlanData()
                LoadServObj()
                FormatContainer()
            Else
                LoadPlanData()
                LoadServObj()

            End If
        Else
            StartPlansTransaction()
            StartServObjTrasaction()
        End If

        oPlans.Visible = True

    End Sub 'ActionOnPlans_Load

    Private Sub FormatContainer()
        With oPlans 'cntPlans
            .Visible = False
            formcap = " for "
            .Text = ReferToPlan + formcap + openfirst
            .Command1.Enabled = False

            mAssessment_key = 0
            mAsmdone_key = 0
            mServObj_key = 0
            mStafEval_key = 0
            mUnit_key = 0

            ' Set up Responsible listbox list items
            AllStaffTable.Columns.Add("StaffName")
            AllStaffTable.Columns.Add("StaffKey")
            Dim r As Integer
            For r = 0 To allStaff.GetUpperBound(0)
                AllStaffTable.Rows.Add(New Object() {allStaff(r).StaffName, allStaff(r).StaffKey})
            Next
            .Combo1.DataSource = AllStaffTable
            .Combo1.DisplayMember = "StaffName"
            .Combo1.ValueMember = "StaffKey"
            ' Set up Discipline listbox list items
            AllDiscTable.Columns.Add("Discipline")
            For r = 0 To alldisc.GetUpperBound(0)
                AllDiscTable.Rows.Add(New Object() {alldisc(r)})
            Next
            .PickFly1.DataSource = AllDiscTable
            .PickFly1.DisplayMember = "Discipline"
            .PickFly1.ValueMember = "Discipline"
            ' Set up Assessment listbox list items
            AllAssessTable.Columns.Add("AssessTitle")
            AllAssessTable.Columns.Add("AssessKey")
            For r = 0 To allAssess.GetUpperBound(0)
                AllAssessTable.Rows.Add(New Object() {allAssess(r).Assessment, allAssess(r).AssessKey})
            Next
            '.Combo4.DataSource = AllAssessTable
            '.Combo4.DisplayMember = "AssessTitle"
            '.Combo4.ValueMember = "AssessKey"
            Dim looper As Integer
            For looper = 0 To allAssess.GetUpperBound(0)
                .Combo4.Items.Add(allAssess(looper).Assessment)
            Next


            .Gsel1.DataGrid.DataSource = dsPlans
            .Gsel1.DataGrid.DataMember = "Plans"

            Dim ts1 As New DataGridTableStyle
            ts1.MappingName = "Plans"

            FormatGsel("Plans", .GSel1)

            '1. datename(month,effective)+' '+datename(day,effective)+', '+datename(year,effective) as effective, 
            '2. meet_time, 
            '3. effective as bogus, 
            '4. plan_key from 
            With ts1.GridColumnStyles
                ts1.GridColumnStyles.Add(New DataGridTimePickerColumn)
                With .Item(0)
                    .HeaderText = "Plan Folders"
                    .MappingName = "effective"
                    .Width = 0.49 * oPlans.Gsel1.DataGrid.Width '50 '.Gsel1.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(1)
                    .HeaderText = "Meeting Time"
                    .MappingName = "meet_time"
                    .Width = 0.49 * oPlans.Gsel1.DataGrid.Width  '50 '.Gsel1.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
            End With
            .Gsel1.DataGrid.TableStyles.Add(ts1)
            .Gsel1.DataGrid.CaptionVisible = False
            .Gsel1.gInsert.Enabled = permitted("Plans", "Insert")
            .Gsel1.gEdit.Enabled = permitted("Plans", "Update")
            .Gsel1.gDelete.Enabled = permitted("Plans", "Delete")
            .Gsel1.gOK.Width = .Gsel1.DataGrid.Width * 0.5
            .Gsel1.gInsert.Visible = True
            .Gsel1.gEdit.Visible = True
            .Gsel1.gDelete.Visible = True
            .Gsel1.gOK.Visible = False
            .Gsel1.gCancel.Visible = False

            .Gsel2.DataGrid.DataSource = dsServObj
            .Gsel2.DataGrid.DataMember = "ServObj"
            Dim ts2 As New DataGridTableStyle
            ts2.MappingName = "ServObj"

            FormatGsel("ServObj", .GSel2)

            With ts2.GridColumnStyles
                ts2.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(0)
                    .HeaderText = "Obj #"
                    .MappingName = "objno"
                    .Width = 0.2 * oPlans.Gsel2.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts2.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(1)
                    .HeaderText = "Objective Title"
                    .MappingName = "title"
                    .Width = 0.49 * oPlans.Gsel2.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts2.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(2)
                    .HeaderText = ReferToCli '"Person"
                    .MappingName = "clifull"
                    .Width = 0.3 * oPlans.Gsel2.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts2.GridColumnStyles.Add(New DataGridTextBoxColumn)
                oPlans.Gsel2.DataGrid.TableStyles.Add(ts2)
            End With
            .Gsel2.DataGrid.CaptionVisible = False
            .Gsel2.gInsert.Enabled = permitted("servobj", "Insert")
            .Gsel2.gEdit.Enabled = permitted("servobj", "Update")
            .Gsel2.gDelete.Enabled = permitted("servobj", "Delete")
            .Gsel2.gInsert.Visible = True
            .Gsel2.gEdit.Visible = True
            .Gsel2.gDelete.Visible = True
            .Gsel2.gOK.Visible = False
            .Gsel2.gCancel.Visible = False

            .Text1.DataBindings.Add("Text", dsServObj, "ServObj.objno") ' 0.  objno,
            .Text2.DataBindings.Add("Text", dsServObj, "ServObj.title") ' 1.  title,
            ' 2.  rtrim(clients.fname)+' '+rtrim(clients.lname) as clifull,
            '.Start.DataBindings.Add("Value", dsServObj, "ServObj.startdate") ' 3.  startdate,
            '.Target.DataBindings.Add("Value", dsServObj, "ServObj.target") ' 4.  target,
            '.Completed.DataBindings.Add("Value", dsServObj, "ServObj.completed") ' 5.  completed,
            .Start.DataBindings.Add("Text", dsServObj, "ServObj.startdate") ' 3.  startdate,
            .Target.DataBindings.Add("Text", dsServObj, "ServObj.target") ' 4.  target,
            .Completed.DataBindings.Add("Text", dsServObj, "ServObj.completed") ' 5.  completed,
            .Edit1.DataBindings.Add("Text", dsServObj, "ServObj.objective") ' 6.  objective,
            ' 7.  cyclemon,
            ' 8.  cycleday,
            .Edit2.DataBindings.Add("Text", dsServObj, "ServObj.notes") ' 9. notes,
            ' 10. resp_key,
            ' 11. rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle as resfull,
            ' 12. discipline, 
            ' 13. assessment_key, 
            ' 14. asmdone_key,
            ' 15.  '' as title2, 
            ' 16. mpf_key, 
            ' 17. Plans_key 
            .Gsel2.gEdit.Enabled = False
            .Gsel2.gInsert.Enabled = False
            .Gsel2.gDelete.Enabled = False
            FindStaff(0)
            cycleme()
            'oClients = CreateObject("ADODB.Recordset")
            'oClients.ActiveConnection = oConnection
            'oClients.Open("select admitted from clients where client_key=" + LTrim(Str(openclikey)), , 1, 3)
            'elog = ""
            'this.admitted = oClients.fields("admitted").value
            'oClients.Close()
            'oClients = ""
            enabler(False)
            If dsPlans.Tables(0).Rows.Count > 0 Then
                .Gsel2.gEdit.Enabled = True
                .Gsel2.gInsert.Enabled = True
                .Gsel2.gDelete.Enabled = UserIsSysAdmin
            End If
            .Visible = True
        End With 'oPlans

    End Sub
    Private Sub enabler(ByVal param As Boolean)
        With oPlans
            .Text1.Enabled = param
            .Text2.Enabled = param
            .Combo1.Enabled = param
            .Combo2.Enabled = param
            .Combo3.Enabled = param
            .Combo4.Enabled = param
            .PickFly1.Enabled = param
            .Spinner1.Enabled = param
            .Start.Enabled = param
            .Target.Enabled = param
            .Completed.Enabled = param
            If param Then
                .Edit1.ReadOnly = False
                .Edit1.BackColor = ActiveBackColor
                .Edit1.ForeColor = ActiveForeColor
                .Edit2.ReadOnly = False
                .Edit2.BackColor = ActiveBackColor
                .Edit2.ForeColor = ActiveForeColor
            Else
                .Edit1.ReadOnly = True
                .Edit1.BackColor = DisabledBackColor
                .Edit1.ForeColor = DisabledForeColor
                .Edit2.ReadOnly = True
                .Edit2.BackColor = DisabledBackColor
                .Edit2.ForeColor = DisabledForeColor
            End If
        End With 'oPlans
    End Sub
    Private Sub cycleme()
        Dim curdex As Integer = 0
        If dsServObj.Tables(0).Rows.Count > 0 And oPlans.Gsel2.DataGrid.CurrentRowIndex < 0 Then
            curdex = 0
        Else
            curdex = oPlans.Gsel2.DataGrid.CurrentRowIndex
        End If
        If dsServObj.Tables(0).Rows.Count <= 0 Then
            With oPlans
                .Combo2.Text = ""
                .Spinner1.Visible = True
                .Combo3.Visible = True
                ReDim FreqRay(2)
                FreqRay(0) = "Every"
                FreqRay(1) = "As Necessary"
                FreqRay(2) = "Once"
                .Combo2.DataSource = FreqRay
                ReDim MonDays(3)
                MonDays(0) = "Month"
                MonDays(1) = "Months"
                MonDays(2) = "Day"
                MonDays(3) = "Days"
                .Combo3.DataSource = MonDays
                .Combo3.Text = ""
            End With
            'elseif me.gsel2.dataray[me.gsel2.list.listindex,8]==-1 and me.gsel2.dataray[me.gsel2.list.listindex,9]==-1
        ElseIf dsServObj.Tables(0).Rows(curdex)(7) = -1 And dsServObj.Tables(0).Rows(curdex)(8) = -1 Then
            With oPlans
                .Combo2.Text = "As Necessary"
                .Spinner1.Visible = False
                .Combo3.Visible = False
            End With
            'elseif me.gsel2.dataray[me.gsel2.list.listindex,9]==0 and me.gsel2.dataray[me.gsel2.list.listindex,8] > 0
        ElseIf dsServObj.Tables(0).Rows(curdex)(8) = 0 And dsServObj.Tables(0).Rows(curdex)(7) > 0 Then
            With oPlans
                .Combo2.Text = "Every"
                .Spinner1.Visible = True
                .Spinner1.Value = dsServObj.Tables(0).Rows(curdex)(7)
                .Combo3.Visible = True
            End With
            ReDim MonDays(1)
            If dsServObj.Tables(0).Rows(curdex)(7) = 1 Then
                MonDays(0) = "Month"
                MonDays(1) = "Day"
                oPlans.Combo3.DataSource = MonDays
                oPlans.Combo3.Text = "Month"
            Else
                MonDays(0) = "Months"
                MonDays(1) = "Days"
                oPlans.Combo3.DataSource = MonDays
                oPlans.Combo3.Text = "Months"
            End If
            'elseif me.gsel2.dataray[me.gsel2.list.listindex,8]==0 and me.gsel2.dataray[me.gsel2.list.listindex,9] > 0
        ElseIf dsServObj.Tables(0).Rows(curdex)(7) = 0 And dsServObj.Tables(0).Rows(curdex)(8) > 0 Then
            With oPlans
                .Combo2.Text = "Every"
                .Spinner1.Visible = True
                .Spinner1.Value = dsServObj.Tables(0).Rows(curdex)(8)
                .Combo3.Visible = True
            End With
            ReDim MonDays(1)
            If dsServObj.Tables(0).Rows(curdex)(8) = 1 Then
                MonDays(0) = "Month"
                MonDays(1) = "Day"
                oPlans.Combo3.DataSource = MonDays
                oPlans.Combo3.Text = "Month"
            Else
                MonDays(0) = "Months"
                MonDays(1) = "Days"
                oPlans.Combo3.DataSource = MonDays
                oPlans.Combo3.Text = "Months"
            End If
            'elseif me.gsel2.dataray[me.gsel2.list.listindex,9]==0 and me.gsel2.dataray[me.gsel2.list.listindex,8]==0
        ElseIf dsServObj.Tables(0).Rows(curdex)(8) = 0 And dsServObj.Tables(0).Rows(curdex)(7) = 0 Then
            With oPlans
                .Combo2.Text = "Once"
                .Spinner1.Visible = False
                .Combo3.Visible = False
            End With
        Else
            With oPlans
                .Combo2.Text = ""
                .Spinner1.Visible = True
                .Spinner1.Value = 12
                .Combo3.Visible = True
            End With
            ReDim FreqRay(2)
            FreqRay(0) = "Every"
            FreqRay(1) = "As Necessary"
            FreqRay(2) = "Once"
            oPlans.Combo2.DataSource = FreqRay
            ReDim MonDays(3)
            MonDays(0) = "Month"
            MonDays(1) = "Months"
            MonDays(2) = "Day"
            MonDays(3) = "Days"
            oPlans.Combo3.Text = ""
        End If
        'foundassessmentkey=ascan(allassess,me.gsel2.dataray[max(1,me.gsel2.list.listindex),14])
        Dim foundassessmentkey As Integer = 0
        Dim z As Integer
        For z = 0 To allAssess.GetUpperBound(0)
            If allAssess(z).AssessKey = dsServObj.Tables(0).Rows(curdex)(13) Then
                foundassessmentkey = z
                Exit For
            End If
        Next
        oPlans.Combo4.SelectedItem = foundassessmentkey
        'If foundassessmentkey > 0 Then
        '    Me.Combo4.listindex = asubscript(allAssess, foundassessmentkey, 1)
        'Else
        '    Me.Combo4.listindex = 0
        'End If

    End Sub
    Private Sub cyclerefresh()

        With oPlans
            If .Combo2.Text = "Every" Then
                .Spinner1.Visible = True
                .Combo3.Visible = True
                If .Spinner1.Value = 0 Then
                    .Spinner1.Value = 12
                End If
                If .Combo3.Text = "Day" Or .Combo3.Text = "Days" Then
                    '.gsel2.dataray[.gsel2.list.listindex,9]=.spinner1.value
                    dsServObj.Tables(0).Rows(.Gsel2.DataGrid.CurrentRowIndex)(8) = .Spinner1.Value
                    '.gsel2.dataray[.gsel2.list.listindex,8]=0
                    dsServObj.Tables(0).Rows(.Gsel2.DataGrid.CurrentRowIndex)(7) = 0
                Else
                    '.gsel2.dataray[.gsel2.list.listindex,8]=.spinner1.value
                    dsServObj.Tables(0).Rows(.Gsel2.DataGrid.CurrentRowIndex)(7) = .Spinner1.Value
                    '.gsel2.dataray[.gsel2.list.listindex,9]=0
                    dsServObj.Tables(0).Rows(.Gsel2.DataGrid.CurrentRowIndex)(8) = 0
                End If
            ElseIf .Combo2.Text = "As Necessary" Then
                .Spinner1.Visible = False
                .Combo3.Visible = False
                '.gsel2.dataray[.gsel2.list.listindex,9]=-1
                dsServObj.Tables(0).Rows(.Gsel2.DataGrid.CurrentRowIndex)(8) = -1
                '.gsel2.dataray[.gsel2.list.listindex,8]=-1
                dsServObj.Tables(0).Rows(.Gsel2.DataGrid.CurrentRowIndex)(7) = -1
                '.Spinner1.controlsource = ""
            ElseIf .Combo2.Text = "Once" Then
                .Spinner1.Visible = False
                .Combo3.Visible = False
                '.gsel2.dataray[.gsel2.list.listindex,9]=0
                dsServObj.Tables(0).Rows(.Gsel2.DataGrid.CurrentRowIndex)(8) = 0
                '.gsel2.dataray[.gsel2.list.listindex,8]=0
                dsServObj.Tables(0).Rows(.Gsel2.DataGrid.CurrentRowIndex)(7) = 0
            End If
        End With 'oPlans

    End Sub
    Private Sub StartPlansTransaction()
        GetPlansConnection()
        PlansTrans = PlansConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        PlansCmd.Transaction = PlansTrans
        PlansTransCommitted = False
    End Sub
    Private Sub LoadPlanData()

        If PlansTransCommitted Then
            StartPlansTransaction()
        End If

        Dim tq As String = ""
        '0. datename(month,effective)+' '+datename(day,effective)+', '+datename(year,effective) as effective, 
        '1. meet_time, 
        '2. effective as bogus, 
        '3. plan_key from 
        tq = "select datename(month,effective)+' '+datename(day,effective)+', '+datename(year,effective) as effective, meet_time, effective as bogus, plan_key from plans where client_key =" + openclikey.ToString.Trim + " order by effective desc"
        'this.columncontrols[1]="DateBox"
        'this.columncontrols[2]="TextBox"
        Try
            PlansCmd.CommandText = tq
            daPlans.SelectCommand = PlansCmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daPlans)
            daPlans.Fill(dsPlans, "Plans")
            daPlans.InsertCommand = cb.GetInsertCommand()
            Try
                daPlans.UpdateCommand = cb.GetUpdateCommand()
            Catch ex As Exception
                MsgBox("Unable to automatically set the UpdateCommand for Plans", MsgBoxStyle.OkOnly)
                'tq = "UPDATE Plans SET OBJNO=?, TITLE=?, SO_STATE=?, STARTDATE=?,  TARGET=?, COMPLETED=?, MON_BEGINS=?, "
                'tq = tq + "MON_ENDING=?, OBJECTIVE=?, CYCLEMON=?, CYCLEDAY=?, NOTES=?, DISCIPLINE=?, RESP_KEY=?, IN_REVIEW=?, "
                'tq = tq + "DAYCOMP=?, STATUS=?, USEServObjS=?, OBJSIGNOFF=?, SIGNATURE=?, SIGNOFFDATE=?, EXECUTED=? WHERE Plans_KEY=?"

                'daPlans.UpdateCommand = New OdbcCommand(tq, PlansConnection)
                '' 0. OBJNO, 
                'daPlans.UpdateCommand.Parameters.Add("@OBJNO", OdbcType.Char)
                'daPlans.UpdateCommand.Parameters(0).SourceColumn = "OBJNO"
                '' 1. TITLE, 
                'daPlans.UpdateCommand.Parameters.Add("@TITLE", OdbcType.Char)
                'daPlans.UpdateCommand.Parameters(1).SourceColumn = "TITLE"
                '' 3. SO_STATE, 
                'daPlans.UpdateCommand.Parameters.Add("@SO_STATE", OdbcType.Char)
                'daPlans.UpdateCommand.Parameters(2).SourceColumn = "SO_STATE"
                '' 5. STARTDATE, 
                'daPlans.UpdateCommand.Parameters.Add("@STARTDATE", OdbcType.DateTime)
                'daPlans.UpdateCommand.Parameters(3).SourceColumn = "STARTDATE"
                '' 6. TARGET, 
                'daPlans.UpdateCommand.Parameters.Add("@TARGET", OdbcType.DateTime)
                'daPlans.UpdateCommand.Parameters(4).SourceColumn = "TARGET"
                '' 7. COMPLETED, 
                'daPlans.UpdateCommand.Parameters.Add("@COMPLETED", OdbcType.DateTime)
                'daPlans.UpdateCommand.Parameters(5).SourceColumn = "COMPLETED"
                '' 8. MON_BEGINS, 
                'daPlans.UpdateCommand.Parameters.Add("@MON_BEGINS", OdbcType.DateTime)
                'daPlans.UpdateCommand.Parameters(6).SourceColumn = "MON_BEGINS"
                '' 9. MON_ENDING, 
                'daPlans.UpdateCommand.Parameters.Add("@MON_ENDING", OdbcType.DateTime)
                'daPlans.UpdateCommand.Parameters(7).SourceColumn = "MON_ENDING"
                ''10. OBJECTIVE, 
                'daPlans.UpdateCommand.Parameters.Add("@OBJECTIVE", OdbcType.Text)
                'daPlans.UpdateCommand.Parameters(8).SourceColumn = "OBJECTIVE"
                ''11. CYCLEMON, 
                'daPlans.UpdateCommand.Parameters.Add("@CYCLEMON", OdbcType.SmallInt)
                'daPlans.UpdateCommand.Parameters(9).SourceColumn = "CYCLEMON"
                ''12. CYCLEDAY, 
                'daPlans.UpdateCommand.Parameters.Add("@CYCLEDAY", OdbcType.SmallInt)
                'daPlans.UpdateCommand.Parameters(10).SourceColumn = "CYCLEDAY"
                ''13. NOTES, 
                'daPlans.UpdateCommand.Parameters.Add("@NOTES", OdbcType.Text)
                'daPlans.UpdateCommand.Parameters(11).SourceColumn = "NOTES"
                ''15. DISCIPLINE, 
                'daPlans.UpdateCommand.Parameters.Add("@DISCIPLINE", OdbcType.Char)
                'daPlans.UpdateCommand.Parameters(12).SourceColumn = "DISCIPLINE"
                ''16. RESP_KEY, 
                'daPlans.UpdateCommand.Parameters.Add("@RESP_KEY", OdbcType.Int)
                'daPlans.UpdateCommand.Parameters(13).SourceColumn = "RESP_KEY"
                ''17. IN_REVIEW, 
                'daPlans.UpdateCommand.Parameters.Add("@IN_REVIEW", OdbcType.Bit)
                'daPlans.UpdateCommand.Parameters(14).SourceColumn = "IN_REVIEW"
                ''18. DAYCOMP, 
                'daPlans.UpdateCommand.Parameters.Add("@DAYCOMP", OdbcType.SmallInt)
                'daPlans.UpdateCommand.Parameters(15).SourceColumn = "DAYCOMP"
                ''19. STATUS, 
                'daPlans.UpdateCommand.Parameters.Add("@STATUS", OdbcType.Char)
                'daPlans.UpdateCommand.Parameters(16).SourceColumn = "STATUS"
                ''20. USEServObjS, 
                'daPlans.UpdateCommand.Parameters.Add("@USEServObjS", OdbcType.Bit)
                'daPlans.UpdateCommand.Parameters(17).SourceColumn = "USEServObjS"
                ''21. OBJSIGNOFF, 
                'daPlans.UpdateCommand.Parameters.Add("@OBJSIGNOFF", OdbcType.Bit)
                'daPlans.UpdateCommand.Parameters(18).SourceColumn = "OBJSIGNOFF"
                ''22. SIGNATURE,
                'daPlans.UpdateCommand.Parameters.Add("@SIGNATURE", OdbcType.Text)
                'daPlans.UpdateCommand.Parameters(19).SourceColumn = "SIGNATURE"
                ''23. SIGNOFFDATE, 
                'daPlans.UpdateCommand.Parameters.Add("@SIGNOFFDATE", OdbcType.DateTime)
                'daPlans.UpdateCommand.Parameters(20).SourceColumn = "SIGNOFFDATE"
                ''25. EXECUTED, 
                'daPlans.UpdateCommand.Parameters.Add("@EXECUTED", OdbcType.DateTime)
                'daPlans.UpdateCommand.Parameters(21).SourceColumn = "EXECUTED"
                ''26. Plans_KEY
                'daPlans.UpdateCommand.Parameters.Add("@Plans_KEY", OdbcType.Int)
                'daPlans.UpdateCommand.Parameters(22).SourceColumn = "Plans_KEY"
                'daPlans.UpdateCommand.Transaction = daPlans.InsertCommand.Transaction

            End Try
            Try
                daPlans.DeleteCommand = cb.GetDeleteCommand()
            Catch ex As Exception
                daPlans.DeleteCommand = New OdbcCommand("DELETE Plans WHERE Plans_KEY = ?", PlansConnection)
                daPlans.DeleteCommand.Parameters.Add("@Plans_KEY", OdbcType.Int)
                daPlans.DeleteCommand.Parameters(0).Value = "Plans_KEY"
                daPlans.DeleteCommand.Transaction = daPlans.InsertCommand.Transaction
            End Try
        Catch ex As Exception
            MsgBox("Error: Unable to access Plans table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Plans")
        End Try

    End Sub
    Private Sub StartServObjTrasaction()
        GetPlansDtlConnection()
        ServObjTrans = ServObjConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        ServObjCmd.Transaction = ServObjTrans
        ServObjTransCommitted = False
    End Sub
    Private Sub LoadServObj()
        If ServObjTransCommitted Then
            StartServObjTrasaction()
        End If
        Dim tq As String = ""
        ' 0.  objno,
        ' 1.  title,
        ' 2.  rtrim(clients.fname)+' '+rtrim(clients.lname) as clifull,
        ' 3.  startdate,
        ' 4.  target,
        ' 5.  completed,
        ' 6.  objective,
        ' 7.  cyclemon,
        ' 8.  cycleday,
        ' 9.  notes,Plans.
        ' 10. resp_key,
        ' 11. rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle as resfull,
        ' 12. discipline, 
        ' 13. assessment_key, 
        ' 14. asmdone_key,
        ' 15.  '' as title2, 
        ' 16. mpf_key, 
        ' 17. servobj_key 

        tq = "select objno,title,rtrim(clients.fname)+' '+rtrim(clients.lname) as clifull,startdate,target,completed,objective,cyclemon,cycleday,notes,servobj.resp_key,rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle as resfull,"
        tq = tq + " discipline, assessment_key, asmdone_key, '' as title2, mpf_key, servobj_key from servobj left outer join staff on servobj.resp_key=staff.staff_key left outer join clients on servobj.client_key=clients.client_key "
        tq = tq + "where plan_key=" + dsPlans.Tables(0).Rows(oPlans.GSel1.DataGrid.CurrentRowIndex)(3).ToString.Trim + " and plan_key>0 and servobj.client_key =" + openclikey.ToString.Trim + " order by objno"

        Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daServObj)
        Try
            ServObjCmd.CommandText = tq
            daServObj.SelectCommand = ServObjCmd
            daServObj.Fill(dsServObj, "ServObj")
            'if rowcount =0
            '.query = "Select objno,Plans.title,rtrim(clients.fname)+' '+rtrim(clients.lname) as clifull,startdate,target,completed,objective,cyclemon,cycleday,notes,Plans.resp_key,rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle as resfull,"
            '.query = .query + " discipline, Plans.assessment_key, asmdone_key, assessments.title, mpf_key, Plans_key from Plans left outer join staff on Plans.resp_key=staff.staff_key left outer join clients on Plans.client_key=clients.client_key "
            '.query=.query+"left outer join assessments on assessments.assessment_key=Plans.assessment_key where plan_key="+ltrim(str(me.gsel1.dataray[max(1,me.gsel1.list.listindex),4]))+" and plan_key>0 and Plans.client_key ="
            '.query = .query + Trim(Str(openclikey)) + " order by objno"
            daServObj.InsertCommand = cb.GetInsertCommand()
            Try
                daServObj.UpdateCommand = cb.GetUpdateCommand()
            Catch ex As Exception

                tq = "update servobj set objno=?,title=?,startdate=?,target=?,completed=?,objective=?,cyclemon=?,cycleday=?,notes=?,resp_key=?,"
                tq = tq + " discipline=?, assessment_key=?, asmdone_key=?,mpf_key=? WHERE servobj_key=?"

                daServObj.UpdateCommand = New OdbcCommand(tq, ServObjConnection)
                ' 0. objno=?,
                daServObj.UpdateCommand.Parameters.Add("@OBJNO", OdbcType.Char)
                daServObj.UpdateCommand.Parameters(0).SourceColumn = "OBJNO"
                ' 1. title=?,
                daServObj.UpdateCommand.Parameters.Add("@TITLE", OdbcType.Char)
                daServObj.UpdateCommand.Parameters(1).SourceColumn = "TITLE"
                ' 2. startdate=?,
                daServObj.UpdateCommand.Parameters.Add("@STARTDATE", OdbcType.DateTime)
                daServObj.UpdateCommand.Parameters(2).SourceColumn = "STARTDATE"
                ' 3. target=?,
                daServObj.UpdateCommand.Parameters.Add("@TARGET", OdbcType.DateTime)
                daServObj.UpdateCommand.Parameters(3).SourceColumn = "TARGET"
                ' 4. completed=?,
                daServObj.UpdateCommand.Parameters.Add("@COMPLETED", OdbcType.DateTime)
                daServObj.UpdateCommand.Parameters(4).SourceColumn = "COMPLETED"
                ' 5. objective=?,
                daServObj.UpdateCommand.Parameters.Add("@OBJECTIVE", OdbcType.Text)
                daServObj.UpdateCommand.Parameters(5).SourceColumn = "OBJECTIVE"
                ' 6. cyclemon=?
                daServObj.UpdateCommand.Parameters.Add("@CYCLEMON", OdbcType.SmallInt)
                daServObj.UpdateCommand.Parameters(6).SourceColumn = "CYCLEMON"
                ' 7. cycleday=?,
                daServObj.UpdateCommand.Parameters.Add("@CYCLEDAY", OdbcType.SmallInt)
                daServObj.UpdateCommand.Parameters(7).SourceColumn = "CYCLEDAY"
                ' 8. notes=?,
                daServObj.UpdateCommand.Parameters.Add("@NOTES", OdbcType.Text)
                daServObj.UpdateCommand.Parameters(8).SourceColumn = "NOTES"
                ' 9. resp_key=?,"
                daServObj.UpdateCommand.Parameters.Add("@RESP_KEY", OdbcType.Int)
                daServObj.UpdateCommand.Parameters(9).SourceColumn = "RESP_KEY"
                '10. discipline=?, 
                daServObj.UpdateCommand.Parameters.Add("@DISCIPLINE", OdbcType.Char)
                daServObj.UpdateCommand.Parameters(10).SourceColumn = "DISCIPLINE"
                '11. assessment_key=?, 
                daServObj.UpdateCommand.Parameters.Add("@ASSESSMENT_KEY", OdbcType.Int)
                daServObj.UpdateCommand.Parameters(11).SourceColumn = "ASSESSMENT_KEY"
                '12. asmdone_key=?,
                daServObj.UpdateCommand.Parameters.Add("@ASMDONE_KEY", OdbcType.Int)
                daServObj.UpdateCommand.Parameters(12).SourceColumn = "ASMDONE_KEY"
                '13. mpf_key=? 
                daServObj.UpdateCommand.Parameters.Add("@MPF_KEY", OdbcType.Int)
                daServObj.UpdateCommand.Parameters(13).SourceColumn = "MPF_KEY"
                '14. servobj_key=?"
                daServObj.UpdateCommand.Parameters.Add("@SERVOBJ_KEY", OdbcType.Int)
                daServObj.UpdateCommand.Parameters(14).SourceColumn = "SERVOBJ_KEY"
                daServObj.UpdateCommand.Transaction = daServObj.InsertCommand.Transaction
            End Try
            Try
                daServObj.DeleteCommand = cb.GetDeleteCommand()
            Catch ex As Exception
                daServObj.DeleteCommand = New OdbcCommand("DELETE SERVOBJ WHERE ServObj_KEY = ?", ServObjConnection)
                daServObj.DeleteCommand.Parameters.Add("@SERVOBJ_KEY", OdbcType.Int)
                daServObj.DeleteCommand.Parameters(0).Value = "SERVOBJ_KEY"
                daServObj.DeleteCommand.Transaction = daServObj.InsertCommand.Transaction
            End Try
        Catch ex As Exception
            MsgBox("Error: Unable to access Schedule table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Schedule")
        End Try

        If dsServObj.Tables(0).Rows.Count > 0 Then
            'Me.Gsel2.gEdit.Enabled = True
            'Me.Gsel2.gInsert.Enabled = True
            'Me.Gsel2.gDelete.Enabled = UserIsSysAdmin
            oPlans.GSel2.gInsert.Enabled = permitted("servobj", "Insert")
            oPlans.GSel2.gEdit.Enabled = permitted("servobj", "Update")
            oPlans.GSel2.gDelete.Enabled = permitted("servobj", "Delete")
            Dim AssesKey As Integer = -1
            Dim looper As Integer
            If dsServObj.Tables(0).Rows(0)(13) > 0 Then
                For looper = 0 To allAssess.GetUpperBound(0)
                    If allAssess(looper).AssessKey = dsServObj.Tables(0).Rows(0)(13) Then
                        AssesKey = looper
                        Exit For
                    End If
                Next
            End If
            oPlans.Combo4.SelectedIndex = looper
        End If


    End Sub
    Private Function GetPlansConnection() As OdbcConnection
        Try
            PlansConnection.Open()
            PlansCmd = PlansConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return PlansConnection

    End Function
    Private Function GetPlansDtlConnection() As OdbcConnection
        Try
            ServObjConnection.Open()
            ServObjCmd = ServObjConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return ServObjConnection
    End Function
    Private Sub PerformLogicBindings()
        With oPlans
            AddHandler .GSel1.DataGrid.CurrentCellChanged, AddressOf ActionOn_Gsel1_DataGrid_CurrentCellChanged
            AddHandler .Command1.Click, AddressOf ActionOn_Command1_Click
            AddHandler .GSel1.gInsert.Click, AddressOf ActionOn_Gsel1_Insert_Click
            AddHandler .GSel1.gEdit.Click, AddressOf ActionOn_Gsel1_Edit_Click
            AddHandler .GSel1.gDelete.Click, AddressOf ActionOn_Gsel1_Delete_Click
            AddHandler .GSel1.gOK.Click, AddressOf ActionOn_Gsel1_OK_Click
            AddHandler .GSel1.gCancel.Click, AddressOf ActionOn_Gsel1_Cancel_Click
            AddHandler .GSel2.DataGrid.CurrentCellChanged, AddressOf ActionOn_Gsel2_DataGrid_CurrentCellChanged
            AddHandler .GSel2.gInsert.Click, AddressOf ActionOn_Gsel2_Insert_Click
            AddHandler .GSel2.gEdit.Click, AddressOf ActionOn_Gsel2_Edit_Click
            AddHandler .GSel2.gDelete.Click, AddressOf ActionOn_Gsel2_Delete_Click
            AddHandler .GSel2.gOK.Click, AddressOf ActionOn_Gsel2_OK_Click
            AddHandler .GSel2.gCancel.Click, AddressOf ActionOn_Gsel2_Cancel_Click
            AddHandler .Combo4.SelectedIndexChanged, AddressOf ActionOn_Combo4_SelectedIndexChanged
            AddHandler .Text2.GotFocus, AddressOf ActionOn_Text2_GotFocus
            AddHandler .Edit1.GotFocus, AddressOf ActionOn_Edit1_GotFocus
            AddHandler .Edit2.GotFocus, AddressOf ActionOn_Edit2_GotFocus
            AddHandler .Combo4.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.DataGrid.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gInsert.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gEdit.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gDelete.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gOK.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gCancel.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.DataGrid.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gInsert.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gEdit.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gDelete.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gOK.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gCancel.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Text1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Start.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Target.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Completed.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Combo1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .PickFly1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Combo2.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Spinner1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Combo3.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Command1.GotFocus, AddressOf ActionDisableSpellChkr

        End With 'oPlans
    End Sub

    Friend Sub ActionOn_Gsel1_DataGrid_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs)

        oPlans.BindingContext(dsPlans.Tables(0)).EndCurrentEdit()
        daPlans.Update(dsPlans.Tables(0))
        ClearingServObj = True
        dsServObj.Clear()
        '        If Me.Gsel1.DataGrid.CurrentRowIndex >= 0 Or dsPlans.Tables(0).Rows.Count > 0 Then
        LoadServObj()
        ClearingServObj = False
        oPlans.GSel2.DataGrid.CurrentRowIndex = 0
        'Me.Gsel2.DataGrid.Refresh()
        cycleme()
        FindStaff(0)
        '        End If

    End Sub 'ActionOnDataGrid1_CurrentCellChanged

    Private Sub FindStaff(ByVal GridDex As Integer)
        If dsServObj.Tables(0).Rows.Count > 0 Then
            If dsServObj.Tables(0).Rows(GridDex)(10) > 0 Then
                Dim StaffDex As Integer = 0
                Dim z As Integer
                For z = 0 To allStaff.GetUpperBound(0)
                    If allStaff(z).StaffKey = dsServObj.Tables(0).Rows(GridDex)(10) Then
                        StaffDex = z
                        Exit For
                    End If
                Next
                oPlans.Combo1.SelectedItem = StaffDex
            End If
        End If
    End Sub

    Friend Sub ActionOn_Command1_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        Dim rightsok As String = ""
        If Not permitted("ASSESSMENTS_DONE", "INSERT,UPDATE,SELECT") Then
            rightsok = rightsok + "ASSESSMENTS_DONE - INSERT,UPDATE,SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("ASSESSMENT_SECTION_DONE", "INSERT,UPDATE,SELECT") Then
            rightsok = rightsok + "ASSESSMENT_SECTION_DONE - INSERT,UPDATE,SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("ASSESSMENT_ANSWERS", "INSERT,UPDATE,SELECT") Then
            rightsok = rightsok + "ASSESSMENT_ANSWERS - INSERT,UPDATE,SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("ASSESSMENTS", "SELECT") Then
            rightsok = rightsok + "ASSESSMENTS - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("ASSESS_SECTION", "SELECT") Then
            rightsok = rightsok + "ASSESS_SECTION - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("ASSESSQUES", "SELECT") Then
            rightsok = rightsok + "ASSESSQUES - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("ASPOSANSWR", "SELECT") Then
            rightsok = rightsok + "ASPOSANSWR - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("NEEDS", "SELECT") Then
            rightsok = rightsok + "NEEDS - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("STRENGTHS", "SELECT") Then
            rightsok = rightsok + "STRENGTHS - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("RECOMMENDATIONS", "SELECT") Then
            rightsok = rightsok + "RECOMMENDATIONS - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("SERVOBJ", "SELECT") Then
            rightsok = rightsok + "SERVOBJ - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("OBJECTIV", "SELECT") Then
            rightsok = rightsok + "OBJECTIV - SELECT" + Chr(13) + Chr(10)
        End If
        If Not permitted("ASSISDEV", "SELECT") Then
            rightsok = rightsok + "ASSISDEV - SELECT" + Chr(13) + Chr(10)
        End If

        With oPlans
            If "" = rightsok Then
                .Visible = False
                FromToDo = False
                FromPlans = True
                ' 0.  objno,
                ' 1.  title,
                ' 2.  rtrim(clients.fname)+' '+rtrim(clients.lname) as clifull,
                ' 3.  startdate,
                ' 4.  target,
                ' 5.  completed,
                ' 6.  objective,
                ' 7.  cyclemon,
                ' 8.  cycleday,
                ' 9.  notes,Plans.
                ' 10. resp_key,
                ' 11. rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle as resfull,
                ' 12. discipline, 
                ' 13. assessment_key, 
                ' 14. asmdone_key,
                ' 15.  '' as title2, 
                ' 16. mpf_key, 
                ' 17. servobj_key 
                mAssessment_key = dsServObj.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(13)
                mAsmdone_key = dsServObj.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(14)
                mServObj_key = dsServObj.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(17)
                mStafEval_key = 0
                mUnit_key = 0
                Dim AssessorForm As New PPSmain.Assessor
                AssessorForm.ShowDialog()
                FromPlans = False
                '*do form assessor with oPlans.gsel2.dataray[max(1,oPlans.gsel2.list.listindex),13], oPlans.gsel2.dataray[max(1,oPlans.gsel2.list.listindex),14], oPlans.gsel2.dataray[max(1,oPlans.gsel2.list.listindex),15]
                .Visible = True
                '*massessment_key, masmdone_key, mservobj_key
                '*!*	1. objno,
                '*!*	2. title,
                '*!*	3. rtrim(clients.fname)+' '+rtrim(clients.lname) as clifull,
                '*!*	4. startdate,
                '*!*	5. target,
                '*!*	6. completed,
                '*!*	7. objective,
                '*!*	8. cyclemon,
                '*!*	9. cycleday,
                '*!*	10. notes,
                '*!*	11. servobj.resp_key,
                '*!*	12. rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle as resfull
                '*!*	13. discipline, 
                '*!*	14. assessment_key, 
                '*!*	15. asmdone_key, 
                '*!*	16. servobj_key 
            End If
        End With 'oPlans

        If "" <> rightsok Then
            MsgBox("You do not have sufficient rights to perform this function" + Chr(13) + Chr(10) + "Please make sure you have the following rights which are necessary to perform this function:" + Chr(13) + Chr(10) + Chr(13) + Chr(10) + rightsok, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
        End If

    End Sub 'ActionOnCommand1_Click

    Friend Sub ActionOn_Gsel1_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oPlans
            .GSel1.gDelete.Visible = False
            .GSel1.gInsert.Visible = False
            .GSel1.gEdit.Visible = False
            .GSel1.gOK.Visible = True
            .GSel1.gCancel.Visible = True
            .GSel1.DataGrid.ReadOnly = False
            .GSel1.DataGrid.AllowNavigation = True
            .GSel1.DataGrid.Enabled = True
            .GSel2.gInsert.Enabled = False
            .GSel2.gEdit.Enabled = False
            .GSel2.DataGrid.ReadOnly = True
            .GSel2.DataGrid.AllowNavigation = False
            .GSel2.DataGrid.Enabled = False
            Try
                .BindingContext(dsPlans.Tables(0)).EndCurrentEdit()
                .BindingContext(dsPlans.Tables(0)).Position = .BindingContext(dsPlans.Tables(0)).Count - 1
                .BindingContext(dsPlans.Tables(0)).AddNew()
                .BindingContext(dsPlans.Tables(0)).Position = .BindingContext(dsPlans.Tables(0)).Count - 1
                Dim NewRowDex As Integer = .BindingContext(dsPlans.Tables(0)).Position
                Dim z As Integer
                For z = 0 To dsPlans.Tables(0).Columns.Count - 1
                    If dsPlans.Tables(0).Columns(z).DataType.Name = "String" Then
                        dsPlans.Tables(0).Rows(NewRowDex)(z) = ""
                    ElseIf dsPlans.Tables(0).Columns(z).DataType.Name = "Int32" Or _
                           dsPlans.Tables(0).Columns(z).DataType.Name = "Double" Or _
                           dsPlans.Tables(0).Columns(z).DataType.Name = "Single" Then
                        dsPlans.Tables(0).Rows(NewRowDex)(z) = 0
                    ElseIf dsPlans.Tables(0).Columns(z).DataType.Name = "Boolean" Then
                        dsPlans.Tables(0).Rows(NewRowDex)(z) = False
                    ElseIf dsPlans.Tables(0).Columns(z).DataType.Name = "DateTime" Then
                        dsPlans.Tables(0).Rows(NewRowDex)(z) = #1/1/1900#
                    Else
                        MsgBox("Unhandled datatype in Gsel Insert:  " + dsPlans.Tables(0).Columns(z).DataType.Name, MsgBoxStyle.Information + MsgBoxStyle.OkOnly, "Need to Add code to DataGrid1 Insert")
                    End If
                Next
                .GSel1.DataGrid.CurrentRowIndex = .BindingContext(dsPlans.Tables(0)).Count - 1
                .GSel1.DataGrid.Refresh()
                dsPlans.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(dsPlans.Tables(0).Columns.Count - 1) = GetaKey("Plans")
            Catch ex As Exception
                'No Action Taken
            End Try
        End With 'oPlans

    End Sub 'ActionOn_g1Insert_Click

    Friend Sub ActionOn_Gsel1_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oPlans
            dsPlans.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex).BeginEdit()
            .GSel1.DataGrid.ReadOnly = False
            .GSel1.DataGrid.AllowNavigation = False
            .GSel1.DataGrid.Enabled = True
            .GSel1.DataGrid.Enabled = False
            .GSel1.gDelete.Visible = False
            .GSel1.gInsert.Visible = False
            .GSel1.gEdit.Visible = False
            .GSel1.gOK.Visible = True
            .GSel1.gCancel.Visible = True
            .GSel2.gInsert.Enabled = False
            .GSel2.gEdit.Enabled = False
            .GSel2.DataGrid.ReadOnly = True
            .GSel2.DataGrid.AllowNavigation = False
            .GSel2.DataGrid.Enabled = False
        End With 'oPlans

    End Sub 'ActionOn_g1Edit_Click

    Friend Sub ActionOn_Gsel1_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oPlans
            .BindingContext(dsPlans.Tables(0)).RemoveAt(.GSel1.DataGrid.CurrentRowIndex)
            dsPlans.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex).EndEdit()
            daPlans.Update(dsPlans.Tables(0))
            If dsPlans.Tables(0).Rows.Count = 0 Then
                .GSel1.gDelete.Enabled = False
            End If
        End With 'oPlans

    End Sub 'ActionOn_g1Delete_Click

    Friend Sub ActionOn_Gsel1_OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        'With thisform.gsel2
        '    .list.enabled = True
        '    .binsert.enabled = True
        '    .bedit.enabled = True
        '    .bdelete.enabled = True
        '    .list.refresh()
        'End With
        With oPlans
            .Text1.Enabled = False
            .Text2.Enabled = False
            .Start.Enabled = False
            .Target.Enabled = False
            .Completed.Enabled = False
            .Combo1.Enabled = False
            .Combo2.Enabled = False
            .Spinner1.Enabled = False
            .Combo3.Enabled = False
            .Combo4.Enabled = False
            .Command1.Enabled = False
            .Edit1.ReadOnly = True
            .Edit1.BackColor = DisabledBackColor
            .Edit1.ForeColor = DisabledForeColor
            .Edit2.ReadOnly = True
            .Edit2.BackColor = DisabledBackColor
            .Edit2.ForeColor = DisabledForeColor
            .PickFly1.Enabled = False
            .GSel2.gInsert.Enabled = permitted("servobj", "Insert")
            .GSel2.gEdit.Enabled = permitted("servobj", "Update")
            .GSel2.gDelete.Enabled = permitted("servobj", "Delete")
            .GSel1.DataGrid.ReadOnly = True
            .GSel1.DataGrid.AllowNavigation = True
            .GSel1.DataGrid.Enabled = True
            .GSel2.DataGrid.ReadOnly = True
            .GSel2.DataGrid.AllowNavigation = True
            .GSel2.DataGrid.Enabled = True
            Dim DiffDays As Integer
            If CurDateWas <> dsPlans.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(0) Then 'thisform.gsel1.dataray[max(1,thisform.gsel1.list.listindex),1]
                Dim z As Integer
                For z = 0 To dsServObj.Tables(0).Rows.Count - 1 'thisform.gsel2.rowcount
                    DiffDays = DateDiff(DateInterval.Day, dsPlans.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(0), CurDateWas)
                    'If at("/", thisform.curdatewas) > 0 Then
                    '    diffdays=ctod(thisform.gsel1.dataray[max(1,thisform.gsel1.list.listindex),1])-ctod(thisform.curdatewas)
                    'Else
                    '    diffdays=ctod(thisform.gsel1.dataray[max(1,thisform.gsel1.list.listindex),1])-ltod(thisform.curdatewas)
                    'End If
                    If dsServObj.Tables(0).Rows(z)(3) > #1/1/1900# Then
                        dsServObj.Tables(0).Rows(z)(3) = DateAdd(DateInterval.Day, DiffDays, dsServObj.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex)(3))
                        dsServObj.Tables(0).Rows(z)(4) = DateAdd(DateInterval.Day, DiffDays, dsServObj.Tables(0).Rows(z)(4))
                        Dim tranmodi As String = ""
                        'tranmodi="UPDATE SERVOBJ SET startdate='"+dsServObj.Tables(0).Rows(z)(3)+"', target='"+dsServObj.Tables(0).Rows(z)(4)+"' WHERE "+thisform.gsel2.fielname[alen(thisform.gsel2.dataray,2)]+"="+str(thisform.gsel2.dataray[z,alen(thisform.gsel2.dataray,2)],10,0)
                        tranmodi = "UPDATE SERVOBJ SET startdate='" + dsServObj.Tables(0).Rows(z)(3).ToString + "', target='" + dsServObj.Tables(0).Rows(z)(4).ToString + "' WHERE servobj_key =" + dsServObj.Tables(0).Rows(z)(17).ToString.Trim '+str(thisform.gsel2.dataray[z,alen(thisform.gsel2.dataray,2)],10,0)
                        DeferredUpdateCount = DeferredUpdateCount + 1
                        ReDim deferredupdates(DeferredUpdateCount)
                        deferredupdates(DeferredUpdateCount) = tranmodi
                    End If
                Next
            End If
            'this.parent.dataray[this.parent.list.listindex,1]=dtol(alltrim(this.parent.dataray[this.parent.list.listindex,3]))
            dsPlans.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(0) = dsPlans.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(2)

            dsPlans.Tables("Plans").Rows(.GSel1.DataGrid.CurrentRowIndex).EndEdit()
            daPlans.Update(dsPlans.Tables("Plans"))
            .GSel1.gEdit.Text = "Edit"
            .GSel1.gDelete.Visible = True
            .GSel1.gInsert.Visible = True
            .GSel1.gEdit.Visible = True
            .GSel1.gOK.Visible = False
            .GSel1.gCancel.Visible = False
            .GSel1.gInsert.Enabled = permitted("Plans", "Insert")
            .GSel1.gEdit.Enabled = permitted("Plans", "Update")
            .GSel1.gDelete.Enabled = permitted("Plans", "Delete")
            'soEnabler(False)
        End With 'oPlans

        cycleme()
        inedit = 1

    End Sub 'ActionOn_g1OK_Click

    Friend Sub ActionOn_Gsel1_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oPlans
            .BindingContext(dsPlans.Tables(0)).CancelCurrentEdit()
            dsPlans.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex).RejectChanges()
            If inedit Then
                dsPlans.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex).CancelEdit()
            Else
                .BindingContext(dsPlans.Tables(0)).RemoveAt(.GSel1.DataGrid.CurrentRowIndex)
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel1.DataGrid.DataSource, .GSel1.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel1.DataGrid.Refresh()
            .GSel1.gDelete.Visible = True
            .GSel1.gInsert.Visible = True
            .GSel1.gEdit.Visible = True
            .GSel1.gDelete.Enabled = permitted("plans", "Insert")
            .GSel1.gInsert.Enabled = permitted("plans", "Insert")
            .GSel1.gEdit.Enabled = permitted("plans", "Insert")
            .GSel1.gOK.Visible = False
            .GSel1.gCancel.Visible = False
            .GSel2.gInsert.Enabled = permitted("servobj", "Insert")
            .GSel2.gEdit.Enabled = permitted("servobj", "Update")
            .GSel2.gDelete.Enabled = permitted("servobj", "Delete")
            .GSel1.DataGrid.ReadOnly = False
            .GSel1.DataGrid.AllowNavigation = True
            .GSel1.DataGrid.Enabled = True
            .GSel2.DataGrid.ReadOnly = True
            .GSel2.DataGrid.AllowNavigation = True
            .GSel2.DataGrid.Enabled = True
        End With 'oPlans

    End Sub 'ActionOn_g1Cancel_Click

    Friend Sub ActionOn_Gsel2_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oPlans
            .GSel2.gDelete.Visible = False
            .GSel2.gInsert.Visible = False
            .GSel2.gEdit.Visible = False
            .GSel2.gOK.Visible = True
            .GSel2.gCancel.Visible = True
            .GSel2.DataGrid.ReadOnly = False
            .GSel2.DataGrid.AllowNavigation = True
            .GSel2.DataGrid.Enabled = True
            .GSel1.gInsert.Enabled = False
            .GSel1.gEdit.Enabled = False
            .GSel1.gDelete.Enabled = False
            Try
                .BindingContext(dsServObj.Tables(0)).EndCurrentEdit()
                .BindingContext(dsServObj.Tables(0)).Position = .BindingContext(dsServObj.Tables(0)).Count - 1
                .BindingContext(dsServObj.Tables(0)).AddNew()
                .BindingContext(dsServObj.Tables(0)).Position = .BindingContext(dsServObj.Tables(0)).Count - 1
                Dim NewRowDex As Integer = .BindingContext(dsServObj.Tables(0)).Position
                Dim z As Integer
                For z = 0 To dsServObj.Tables(0).Columns.Count - 1
                    If dsServObj.Tables(0).Columns(z).DataType.Name = "String" Then
                        dsServObj.Tables(0).Rows(NewRowDex)(z) = ""
                    ElseIf dsServObj.Tables(0).Columns(z).DataType.Name = "Int32" Or _
                           dsServObj.Tables(0).Columns(z).DataType.Name = "Double" Or _
                           dsServObj.Tables(0).Columns(z).DataType.Name = "Single" Then
                        dsServObj.Tables(0).Rows(NewRowDex)(z) = 0
                    ElseIf dsServObj.Tables(0).Columns(z).DataType.Name = "Boolean" Then
                        dsServObj.Tables(0).Rows(NewRowDex)(z) = False
                    ElseIf dsServObj.Tables(0).Columns(z).DataType.Name = "DateTime" Then
                        dsServObj.Tables(0).Rows(NewRowDex)(z) = #1/1/1900#
                    Else
                        MsgBox("Unhandled datatype in Gsel Insert:  " + dsServObj.Tables(0).Columns(z).DataType.Name, MsgBoxStyle.Information + MsgBoxStyle.OkOnly, "Need to Add code to DataGrid2 Insert")
                    End If
                Next
                .GSel2.DataGrid.CurrentRowIndex = .BindingContext(dsServObj.Tables(0)).Count - 1
                .GSel2.DataGrid.Refresh()
                dsServObj.Tables("ServObj").Rows(.GSel2.DataGrid.CurrentRowIndex)(dsServObj.Tables(0).Columns.Count - 1) = GetaKey("ServObj")
                enabler(True)
            Catch ex As Exception
                'No Action Taken
            End Try
        End With 'oPlans

    End Sub 'ActionOn_g2Insert_Click

    Friend Sub ActionOn_Gsel2_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oPlans
            dsServObj.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex).BeginEdit()
            .GSel2.DataGrid.ReadOnly = False
            .GSel2.DataGrid.AllowNavigation = False
            .GSel2.DataGrid.Enabled = True
            .GSel2.DataGrid.Enabled = False
            .GSel2.gDelete.Visible = False
            .GSel2.gInsert.Visible = False
            .GSel2.gEdit.Visible = False
            .GSel2.gOK.Visible = True
            .GSel2.gCancel.Visible = True
            .Command1.Enabled = True
            .GSel1.gInsert.Enabled = False
            .GSel1.gEdit.Enabled = False
            .GSel1.gDelete.Enabled = False
        End With 'oPlans

        enabler(True)

    End Sub 'ActionOn_g2Edit_Click

    Friend Sub ActionOn_Gsel2_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oPlans
            .BindingContext(dsServObj.Tables(0)).RemoveAt(.GSel2.DataGrid.CurrentRowIndex)
            dsServObj.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex).EndEdit()
            daServObj.Update(dsServObj.Tables(0))
            If dsServObj.Tables(0).Rows.Count > 0 Then
                .GSel2.gDelete.Enabled = True
            Else
                .GSel2.gDelete.Enabled = False
            End If
        End With 'oPlans

    End Sub 'ActionOn_g2Delete_Click

    Friend Sub ActionOn_Gsel2_OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oPlans
            dsServObj.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex).EndEdit()
            daServObj.Update(dsServObj.Tables(0))
            .GSel2.gDelete.Visible = True
            .GSel2.gInsert.Visible = True
            .GSel2.gEdit.Visible = True
            .GSel2.gOK.Visible = False
            .GSel2.gCancel.Visible = False
            .GSel2.gInsert.Enabled = permitted("ServObj", "Insert")
            .GSel2.gEdit.Enabled = permitted("ServObj", "Update")
            .GSel2.gDelete.Enabled = permitted("ServObj", "Delete")
            .GSel1.gInsert.Enabled = permitted("Plans", "Insert")
            .GSel1.gEdit.Enabled = permitted("Plans", "Update")
            .GSel1.gDelete.Enabled = permitted("Plans", "Delete")
            .GSel1.DataGrid.ReadOnly = False
            .GSel1.DataGrid.AllowNavigation = True
            .GSel1.DataGrid.Enabled = True
            .GSel2.DataGrid.ReadOnly = False
            .GSel2.DataGrid.AllowNavigation = True
            .GSel2.DataGrid.Enabled = True
        End With 'oPlans

        enabler(False)

    End Sub 'ActionOn_g2ok_Click

    Friend Sub ActionOn_Gsel2_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oPlans
            .BindingContext(dsServObj.Tables(0)).CancelCurrentEdit()
            dsServObj.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex).RejectChanges()
            If inedit Then
                dsServObj.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex).CancelEdit()
            Else
                .BindingContext(dsServObj.Tables(0)).RemoveAt(.GSel2.DataGrid.CurrentRowIndex)
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel2.DataGrid.DataSource, .GSel2.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel2.DataGrid.Refresh()
            .GSel2.gDelete.Visible = True
            .GSel2.gInsert.Visible = True
            .GSel2.gEdit.Visible = True
            .GSel2.gDelete.Enabled = permitted("ServObj", "Insert")
            .GSel2.gInsert.Enabled = permitted("ServObj", "Insert")
            .GSel2.gEdit.Enabled = permitted("ServObj", "Insert")
            .GSel2.gOK.Visible = False
            .GSel2.gCancel.Visible = False
            .GSel1.gInsert.Enabled = permitted("Plans", "Insert")
            .GSel1.gEdit.Enabled = permitted("Plans", "Update")
            .GSel1.gDelete.Enabled = permitted("Plans", "Delete")
            .GSel1.DataGrid.ReadOnly = False
            .GSel1.DataGrid.AllowNavigation = True
            .GSel1.DataGrid.Enabled = True
            .GSel2.DataGrid.ReadOnly = False
            .GSel2.DataGrid.AllowNavigation = True
            .GSel2.DataGrid.Enabled = True
        End With 'oPlans

        enabler(False)

    End Sub 'ActionOn_g2Cancel_Click

    Friend Sub ActionOn_Gsel2_DataGrid_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs)

        If Not ClearingServObj Then
            Dim AssesKey As Integer = -1
            Dim looper As Integer
            If dsServObj.Tables(0).Rows(oPlans.GSel2.DataGrid.CurrentRowIndex)(13) > 0 Then
                For looper = 0 To allAssess.GetUpperBound(0)
                    If allAssess(looper).AssessKey = dsServObj.Tables(0).Rows(oPlans.GSel2.DataGrid.CurrentRowIndex)(13) Then
                        AssesKey = looper
                        Exit For
                    End If
                Next
            End If
            oPlans.Combo4.SelectedIndex = AssesKey
        End If

    End Sub 'ActionOnDataGrid2_CurrentCellChanged

    Friend Sub ActionDisableSpellChkr(ByVal sender As Object, ByVal e As System.EventArgs)

        oPlans.btnSpellChkr.Enabled = False

    End Sub 'ActionDisableSpellChkr

    Friend Sub ActionOn_Combo4_SelectedIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs)
        Try
            With oPlans
                If .Combo4.SelectedIndex > -1 Then
                    Dim looper As Integer
                    Dim AssessmentFound As Boolean = False
                    For looper = 0 To allAssess.GetUpperBound(0)
                        If allAssess(looper).Assessment.Trim = .Combo4.Items(.Combo4.SelectedIndex) Then
                            AssessmentFound = True
                            dsServObj.Tables(0).Rows(Math.Max(0, .GSel2.DataGrid.CurrentRowIndex))(13) = allAssess(looper).AssessKey
                            Exit For
                        End If
                    Next
                    If Not AssessmentFound Then
                        .Combo4.SelectedIndex = -1
                    End If
                End If
            End With 'oPlans
        Catch ex As Exception
            'no action taken
        End Try

    End Sub 'ActionOnCombo4_SelectedIndexChanged

    Friend Sub ActionOn_Text2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oPlans
            .btnSpellChkr.Enabled = True
            TextToCheck = .Text2.Text
            ControlBeingChecked = .Text2
        End With 'oPlans

    End Sub 'ActionOnText2_GotFocus

    Friend Sub ActionOn_Edit1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oPlans
            .btnSpellChkr.Enabled = True
            TextToCheck = .Edit1.Text
            ControlBeingChecked = .Edit1
        End With 'oPlans

    End Sub 'ActionOnEdit1_GotFocus

    Friend Sub ActionOn_Edit2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oPlans
            .btnSpellChkr.Enabled = True
            TextToCheck = .Edit2.Text
            ControlBeingChecked = .Edit2
        End With 'oPlans

    End Sub 'ActionOnEdit2_GotFocus

End Class
