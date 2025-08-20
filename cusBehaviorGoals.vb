Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection
Public Class cusBehaviorGoals

    Friend WithEvents oMainForm As PPSDotNet.Form1
    Private oGoals As cntGoals

    'Data Adapters
    Friend daGoals As New OdbcDataAdapter
    Friend daRecommend As New OdbcDataAdapter

    'Data Sets
    Friend dsGoals As New DataSet
    Friend dsRecommend As New DataSet

    'Connections
    Private GoalConnection As New OdbcConnection(strconn)
    Private RecommendConnection As New OdbcConnection(strconn)

    'ODBC Commands
    Private GoalCmd As OdbcCommand
    Private RecommendCmd As OdbcCommand
    Private GoalsInsertCmd As OdbcCommand
    Private GoalsUpdateCommand As OdbcCommand
    Private GoalsDeleteCommand As OdbcCommand
    Private RecommendInsertCommand As OdbcCommand
    Private RecommendUpdateCommand As OdbcCommand
    Private RecommendDeleteCommand As OdbcCommand

    'ODBC Transactions
    Private GoalTrans As OdbcTransaction
    Private RecommendTrans As OdbcTransaction

    'Transaction Flags
    Private RecommendTransCommitted As Boolean
    Private GoalTransCommitted As Boolean

    Friend fromgoalsnum, fromgoalssonum
    Private labname, labelname
    Friend origHeight As Integer
    Friend origWidth As Integer
    Friend MouseIsDown = 0
    Friend inedit As Boolean
    Friend PriorityRay(2) As String
    Friend StatusRay(5) As String

    Friend Structure lstruAllServObj
        Friend ObjTitle As String
        Friend ObjNo As String
        Friend Title As String
        Friend ServObj_key As Integer
    End Structure

    Friend Structure lstruAllServObj2
        Friend ObjNo As String
        Friend ServObj_key As Integer
    End Structure

    Friend Structure lstruAllTobj
        Friend TobjTitle As String
        Friend ObjNo As String
        Friend ProgTitle As String
        Friend Obj_key As Integer
    End Structure

    Friend Structure lstruAllTobj2
        Friend ObjNo As String
        Friend Obj_key As Integer
    End Structure

    Friend Structure lstruAllAssisDev
        Friend DeviceType As String
        Friend AssisDev_key As Integer
    End Structure

    Friend Structure lstruBehaviorPlan
        Friend Choice As String
        Friend Title As String
        Friend Key As Integer
    End Structure

    Friend allservobj() As lstruAllServObj
    Friend allservobj2() As lstruAllServObj2
    Friend alltobj() As lstruAllTobj
    Friend alltobj2() As lstruAllTobj2
    Friend allassisdev() As lstruAllAssisDev
    'Friend behaviorplanchoice(0) As String
    'Friend behaviorplantitle(0) As String
    'Friend behaviorplankey(0) As Integer
    Friend aBehaviorPlan() As lstruBehaviorPlan
    Friend servobjchoice(0) As String
    Friend objchoice(0) As String
    Friend assisdevchoice(0) As String
    Friend rtyperay(7) As String
    Friend WhichGrid As String
    Friend bpdex As Integer

    Private nCurrentCli As Integer = -9

    Friend Sub ActionOnGoals_Load(ByRef oCtrl As cntGoals, ByRef oForm As PPSDotNet.Form1)

        'thisform.holdhelp = helpvect
        'helpvect = "GOALS"
        RecommendTransCommitted = True
        GoalTransCommitted = True

        oGoals = oCtrl
        oMainForm = oForm

        If openclikey <> nCurrentCli Then
            If nCurrentCli = -9 Then
                ' Bind the various container controls 
                ' to procedures of this class
                '------------------------------------
                PerformLogicBindings()

                LoadGoalData()
                LoadRecommendData()
                makerays()

                FormatContainer()
            Else
                LoadGoalData()
                LoadRecommendData()
                makerays()
            End If
        Else
            StartGoalTransaction()
            StartRecommendTransaction()
        End If


    End Sub 'ActionOnGoals_Load

    Private Sub FormatContainer()
        With oGoals
            .Visible = False

            labname = "Goal as indicated by "
            labelname = labname + openfirst
            .Label1.Text = labelname
            Dim formcap, labname2, labelname2 As String
            formcap = " for "
            .Text = mkplural(ReferToGoal) + formcap + openfirst.Trim + " " + openmiddle.Trim + " " + openlast.Trim
            labname2 = "Goal as stated by people close to "
            labelname2 = labname2 + openfirst.Trim
            .Label2.Text = labelname2

            .Gsel1.DataGrid.DataSource = dsGoals
            .Gsel1.DataGrid.DataMember = "Goals"

            FormatGsel("Goals", .GSel1)

            '.Gsel2.DataGrid.DataSource = dsGoals
            .Gsel2.DataGrid.DataSource = dsRecommend
            .GSel2.DataGrid.DataMember = "Recommend"
            .GSel2.HasOptions = True

            FormatGsel("Recommend", .GSel2)

            .Edit1.DataBindings.Add("Text", dsGoals, "Goals.persongoal")
            .Edit2.DataBindings.Add("Text", dsGoals, "Goals.amplified")
            .Edit3.DataBindings.Add("Text", dsGoals, "Goals.notes")


            'Set up datagrid 1
            .Gsel1.gInsert.Enabled = permitted("GOALS", "INSERT")
            .Gsel1.gEdit.Enabled = permitted("GOALS", "UPDATE")
            .Gsel1.gDelete.Enabled = permitted("GOALS", "DELETE")
            .Gsel1.gInsert.Visible = True
            .Gsel1.gEdit.Visible = True
            .Gsel1.gDelete.Visible = True
            .Gsel1.gOK.Visible = False
            .Gsel1.gCancel.Visible = False
            '0. goalno,
            '1. title,
            '2. startdate,
            '3. target,
            '4. completed,
            '5. goalprio,
            '6. persongoal,
            '7. amplified,
            '8. notes,
            '9. goal_key()
            Dim ts1 As New DataGridTableStyle
            ts1.PreferredRowHeight = 30
            ts1.MappingName = "Goals"
            Dim myDataCol3 As New DataGridTextBoxColumn
            With ts1.GridColumnStyles
                ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(0)
                    .HeaderText = "No."
                    .MappingName = "goalno"
                    .Width = 0.09 * oGoals.Gsel1.DataGrid.Width '50 '.Gsel1.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(1)
                    .HeaderText = "Title"
                    .MappingName = "title"
                    .Width = 0.3 * oGoals.Gsel1.DataGrid.Width '300 '.Gsel1.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts1.GridColumnStyles.Add(New DataGridTimePickerColumn)
                With .Item(2)
                    .MappingName = "startdate"
                    .HeaderText = "Start"
                    .Width = 0.12 * oGoals.Gsel1.DataGrid.Width '120
                    .NullText = String.Empty
                End With
                ts1.GridColumnStyles.Add(New DataGridTimePickerColumn)
                With .Item(3)
                    .MappingName = "target"
                    .HeaderText = "Target"
                    .Width = 0.12 * oGoals.Gsel1.DataGrid.Width '120
                    .NullText = String.Empty
                End With
                ts1.GridColumnStyles.Add(New DataGridTimePickerColumn)
                With .Item(4)
                    .MappingName = "completed"
                    .HeaderText = "Completed"
                    .Width = 0.12 * oGoals.Gsel1.DataGrid.Width '120
                    .NullText = String.Empty
                End With
                Dim myDataCol5 As New DataGridComboBoxColumn
                myDataCol5.ComboBox.Name = "GoalPrio"
                'myDataCol5.ComboBox.DataSource = PriorityRay
                Dim z As Integer
                For z = 0 To PriorityRay.GetUpperBound(0)
                    myDataCol5.ComboBox.Items.Add(PriorityRay(z))
                Next
                myDataCol5.ComboBox.Height = (0.5 * myDataCol5.ComboBox.Height) + myDataCol5.ComboBox.Height
                myDataCol5.ComboBox.Width = 0.17 * oGoals.Gsel1.DataGrid.Width
                ts1.GridColumnStyles.Add(myDataCol5)
                With .Item(5)
                    .MappingName = "goalprio"
                    .HeaderText = "Priority"
                    .Width = 0.18 * oGoals.Gsel1.DataGrid.Width '150
                    .NullText = String.Empty
                End With
                ts1.GridColumnStyles.Add(myDataCol3)
                oGoals.Gsel1.DataGrid.TableStyles.Add(ts1)
            End With

            .Gsel1.DataGrid.CaptionVisible = False

            'Set up datagrid 2

            ' 0. recommendations.title,
            ' 1. recommendations.status,
            ' 2. rtype,
            'case when tobj_key>0 then rtrim(objectiv.objno)+' '+objectiv.progtitle when sobj_key>0 then rtrim(servobj.objno)+' '+servobj.title when recommendations.assisdev_key>0 then assisdev.
            '  devicetype when recommendations.status='Behavior Plan' then rtrim(bhvplans.objno)+' '+bhvplans.title else ' ' end 
            ' 3. as number,"
            ' 4. recommendations.sobj_key,
            ' 5. recommendations.tobj_key,
            ' 6. recommendations.assisdev_key,
            ' 7. recommendations.goal_key,
            ' 8. recommendations.accepted,
            ' 9. recommendations.declined
            '10. ,0 as bhvpln_key,
            '11. recommendations.recom




            Dim myDataCol10 As New DataGridComboBoxColumn
            Dim myDataCol11 As New DataGridComboBoxColumn
            Dim myDataCol12 As New DataGridComboBoxColumn
            Dim ts2 As New DataGridTableStyle
            ts2.PreferredRowHeight = 30
            ts2.MappingName = "Recommend"
            With ts2.GridColumnStyles
                ts2.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(0)
                    .HeaderText = "Recommendation"
                    .MappingName = "title"
                    .Width = 0.45 * oGoals.Gsel2.DataGrid.Width '50 '.Gsel1.DataGrid.Width
                    .NullText = String.Empty
                End With
                'myDataCol10.ComboBox.DataSource = StatusRay
                Dim z As Integer
                For z = 0 To StatusRay.GetUpperBound(0)
                    myDataCol10.ComboBox.Items.Add(StatusRay(z))
                Next
                myDataCol10.ComboBox.Name = "RecomendStatus"
                'mydatacol10.ComboBox.DisplayMember=
                'mydatacol10.ComboBox.ValueMember=
                myDataCol10.ComboBox.Height = (0.5 * myDataCol10.ComboBox.Height) + myDataCol10.ComboBox.Height
                myDataCol10.ComboBox.Width = 0.11 * oGoals.Gsel2.DataGrid.Width
                ts2.GridColumnStyles.Add(myDataCol10)
                With .Item(1)
                    .HeaderText = "Status"
                    .MappingName = "status"
                    .Width = 0.12 * oGoals.Gsel2.DataGrid.Width '50 '.Gsel1.DataGrid.Width
                    .NullText = String.Empty
                End With
                'myDataCol11.ComboBox.DataSource = rtyperay
                For z = 0 To rtyperay.GetUpperBound(0)
                    myDataCol11.ComboBox.Items.Add(rtyperay(z))
                Next
                myDataCol11.ComboBox.Name = "RecommendType"
                myDataCol11.ComboBox.Height = (0.5 * myDataCol11.ComboBox.Height) + myDataCol11.ComboBox.Height
                myDataCol11.ComboBox.Width = 0.11 * oGoals.Gsel2.DataGrid.Width
                ts2.GridColumnStyles.Add(myDataCol11)
                With .Item(2)
                    .HeaderText = "Type"
                    .MappingName = "rtype"
                    .Width = 0.12 * oGoals.Gsel2.DataGrid.Width '50 '.Gsel1.DataGrid.Width
                    .NullText = String.Empty
                End With
                'If dsRecommend.Tables("Recommend").Rows(.Gsel2.DataGrid.CurrentRowIndex)(3).tolower.indexof(refertotrain.ToLower) > 0 Then 'lower(trim(.dataray(max(1,.list.listindex),3)))$lower(refertotrain)
                '    '          indextobe=ascan(objchoice,trim(.dataray(.list.listindex,4)),1,0,0,15)
                '    myDataCol12.ComboBox.DataSource = objchoice
                '    '          .textbox4.rowsource = "objchoice"
                '    '          .textbox4.listindex = indextobe
                'ElseIf dsRecommend.Tables("Recommend").Rows(.Gsel2.DataGrid.CurrentRowIndex)(3).tolower.indexof(refertoserv.ToLower) > 0 Then 'lower(trim(.dataray(max(1,.list.listindex),3)))$lower(refertoserv)
                '    '          indextobe=ascan(servobjchoice,trim(.dataray(.list.listindex,4)),1,0,0,15)
                '    myDataCol12.ComboBox.DataSource = servobjchoice
                '    '          .textbox4.rowsource = "servobjchoice"
                '    '          .textbox4.listindex = indextobe
                'ElseIf dsRecommend.Tables("Recommend").Rows(.Gsel2.DataGrid.CurrentRowIndex)(3) = "Assistive Device" Then
                '    '          indextobe=ascan(assisdevchoice,trim(.dataray(.list.listindex,4)),1,0,0,15)
                '    myDataCol12.ComboBox.DataSource = assisdevchoice
                '    '          .textbox4.rowsource = "assisdevchoice"
                '    '          .textbox4.listindex = indextobe
                'ElseIf dsRecommend.Tables("Recommend").Rows(.Gsel2.DataGrid.CurrentRowIndex)(3) = "Behavior Plan" Then
                '    '          indextobe=ascan(behaviorplanchoice,trim(.dataray(.list.listindex,4)),1,0,0,15)
                '    myDataCol12.ComboBox.DataSource = behaviorplanchoice
                '    '          .textbox4.rowsource = "behaviorplanchoice"
                '    '          .textbox4.listindex = indextobe
                'Else
                '    '          .textbox4.rowsource = ""
                'End If
                myDataCol12.ComboBox.Name = "RecommendNumber"
                myDataCol12.ComboBox.Height = (0.5 * myDataCol12.ComboBox.Height) + myDataCol12.ComboBox.Height
                myDataCol12.ComboBox.Width = 0.24 * oGoals.Gsel2.DataGrid.Width
                ts2.GridColumnStyles.Add(myDataCol12)
                With .Item(3)
                    .HeaderText = "Number"
                    .MappingName = "number"
                    .Width = 0.25 * oGoals.Gsel2.DataGrid.Width '50 '.Gsel1.DataGrid.Width
                    .NullText = String.Empty
                End With
            End With
            ts1.GridColumnStyles.Add(myDataCol3)
            oGoals.Gsel2.DataGrid.TableStyles.Add(ts2)

            .Gsel2.DataGrid.CaptionVisible = False

            .Gsel2.gInsert.Enabled = permitted("GOALS", "INSERT")
            .Gsel2.gEdit.Enabled = permitted("GOALS", "UPDATE")
            .Gsel2.gDelete.Enabled = permitted("GOALS", "DELETE")
            .GSel2.gOptions.Enabled = permitted("GOALS", "DELETE")
            .Gsel2.gInsert.Visible = True
            .Gsel2.gEdit.Visible = True
            .Gsel2.gDelete.Visible = True
            .GSel2.gOptions.Visible = True
            .Gsel2.gOK.Visible = False
            .Gsel2.gCancel.Visible = False

            enabler(False, "None")
            .Visible = True
            .btnSpellChkr.Enabled = False
        End With 'oGoals

    End Sub
    Private Sub StartGoalTransaction()
        GetGoalConnection()
        GoalTrans = GoalConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        GoalCmd.Transaction = GoalTrans
        GoalTransCommitted = False
    End Sub
    Private Sub LoadGoalData()
        If GoalTransCommitted Then
            StartGoalTransaction()
        End If
        Dim tq As String
        '0. goalno,
        '1. title,
        '2. startdate,
        '3. target,
        '4. completed,
        '5. goalprio,
        '6. persongoal,
        '7. amplified,
        '8. notes,
        '9. goal_key()
        tq = "select goalno,title,startdate,target,completed,goalprio,persongoal,amplified,notes,goal_key from goals where client_key='" + openclikey.ToString.Trim + "' order by startdate desc,goalno"
        Try
            GoalCmd.CommandText = tq
            daGoals.SelectCommand = GoalCmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daGoals)
            'oConnection.begintransaction()
            daGoals.Fill(dsGoals, "Goals")
            'GoalsInsertCmd = cb.GetInsertCommand()
            'GoalsUpdateCommand = cb.GetUpdateCommand()
            'GoalsDeleteCommand = cb.GetDeleteCommand()
            daGoals.InsertCommand = cb.GetInsertCommand()
            daGoals.UpdateCommand = cb.GetUpdateCommand()
            daGoals.DeleteCommand = cb.GetDeleteCommand()
        Catch ex As Exception
            MsgBox("Error: Unable to access Goals table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Goals")
        End Try

        'Dim relGoalRecomend As DataRelation = dsGoals.Relations.Add("GoalRecommend", _
        '                                      dsGoals.Tables("Goals").Columns("goal_key"), _
        '                                      dsGoals.Tables("Recommend").Columns("goal_key"))



    End Sub
    Private Sub StartRecommendTransaction()
        GetRecommendConnection()
        RecommendTrans = RecommendConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        RecommendCmd.Transaction = RecommendTrans
        RecommendTransCommitted = False
    End Sub
    Private Sub LoadRecommendData()
        If RecommendTransCommitted Then
            StartRecommendTransaction()
        End If
        'have_field = oConnection.Execute("SELECT COLUMN_NAME FROM INFORMATION_SCHEMA.COLUMNS WHERE lower(INFORMATION_SCHEMA.COLUMNS.COLUMN_NAME)='bhvpln_key' AND lower(INFORMATION_SCHEMA.COLUMNS.TABLE_NAME)='recommendations'")
        'If .not.have_field.eof Then
        '     thisform.rec_bhvplan_key=.t.
        '     thisform.bhv_query_bite = "recommendations.bhvpln_key"
        'Else
        '     thisform.rec_bhvplan_key=.f.
        '     thisform.bhv_query_bite = "0 as bhvpln_key"
        '     thisform.gsel2.postcols = 10
        'End If


        ' 0. recommendations.title,
        ' 1. recommendations.status,
        ' 2. rtype,
        'case when tobj_key>0 then rtrim(objectiv.objno)+' '+objectiv.progtitle when sobj_key>0 then rtrim(servobj.objno)+' '+servobj.title when recommendations.assisdev_key>0 then assisdev.
        '  devicetype when recommendations.status='Behavior Plan' then rtrim(bhvplans.objno)+' '+bhvplans.title else ' ' end 
        ' 3. as number,"
        ' 4. recommendations.sobj_key,
        ' 5. recommendations.tobj_key,
        ' 6. recommendations.assisdev_key,
        ' 7. recommendations.goal_key,
        ' 8. recommendations.accepted,
        ' 9. recommendations.declined
        '10. ,0 as bhvpln_key,
        '11. recommendations.recom
        Dim tq As String
        Dim GoalKey As Integer
        If oGoals.GSel1.DataGrid.CurrentRowIndex >= 0 Then
            GoalKey = dsGoals.Tables("Goals").Rows(oGoals.GSel1.DataGrid.CurrentRowIndex)(9)
        Else
            GoalKey = dsGoals.Tables("Goals").Rows(0)(9)
        End If
        If multibhvplans Then
            tq = "select recommendations.title,recommendations.status,rtype,case when tobj_key>0 then rtrim(objectiv.objno)+' '+objectiv.progtitle when sobj_key>0 then rtrim(servobj.objno)+' '+servobj.title when recommendations.assisdev_key>0 then assisdev."
            tq = tq + "devicetype when recommendations.status='Behavior Plan' then rtrim(bhvplans.objno)+' '+bhvplans.title else ' ' end as number,"
            tq = tq + "recommendations.sobj_key,recommendations.tobj_key,recommendations.assisdev_key,recommendations.goal_key,recommendations.accepted,recommendations.declined,0 as bhvpln_key,recommendations.recomend_key from recommendations "
            tq = tq + "left outer join objectiv on recommendations.tobj_key=objectiv.obj_key left outer join servobj on recommendations.sobj_key=servobj.servobj_key left outer join assisdev on recommendations.assisdev_key=assisdev.assisdev_key "
            tq = tq + "left outer join bhvplans on recommendations.bhvpln_key=bhvplans.bhvpln_key join clients on recommendations.client_key=clients.client_key where recommendations.goal_key='" + GoalKey.ToString.Trim + "'"
        Else
            tq = "select recommendations.title,recommendations.status,rtype,case when tobj_key>0 then rtrim(objectiv.objno)+' '+objectiv.progtitle when sobj_key>0 then rtrim(servobj.objno)+' '+servobj.title when recommendations.assisdev_key>0 then assisdev."
            tq = tq + "devicetype when recommendations.status='Behavior Plan' then rtrim(clients.behavobjno)+' '+clients.behavtitle else ' ' end as number,"
            tq = tq + "recommendations.sobj_key,recommendations.tobj_key,recommendations.assisdev_key,recommendations.goal_key,recommendations.accepted,recommendations.declined,0 as bhvpln_key,recommendations.recomend_key from recommendations "
            tq = tq + "left outer join objectiv on recommendations.tobj_key=objectiv.obj_key left outer join servobj on recommendations.sobj_key=servobj.servobj_key left outer join assisdev on recommendations.assisdev_key=assisdev.assisdev_key "
            tq = tq + "join clients on recommendations.client_key=clients.client_key where recommendations.goal_key='" + GoalKey.ToString.Trim + "'"
        End If
        Try
            'GoalCmd.CommandText = tq
            'daGoals.SelectCommand = GoalCmd
            'Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daGoals)
            'daGoals.Fill(dsGoals, "Recommend")
            'Dim keys(0) As DataColumn
            'keys(0) = dsGoals.Tables("Recommend").Columns(11)
            'dsGoals.Tables("Recommend").PrimaryKey = keys
            ''daGoals.Fill(dsRecommend, "Recommend")
            'RecommendInsertCommand = cb.GetInsertCommand()
            RecommendCmd.CommandText = tq
            daRecommend.SelectCommand = RecommendCmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daRecommend)
            daRecommend.Fill(dsRecommend, "Recommend")
            'Dim keys(0) As DataColumn
            'keys(0) = dsGoals.Tables("Recommend").Columns(11)
            'dsGoals.Tables("Recommend").PrimaryKey = keys
            'daGoals.Fill(dsRecommend, "Recommend")
            daRecommend.InsertCommand = cb.GetInsertCommand()
            Try
                daRecommend.UpdateCommand = cb.GetUpdateCommand
            Catch ex2 As Exception
                daRecommend.UpdateCommand = New OdbcCommand("UPDATE RECOMMENDATIONS SET TITLE = ?, STATUS = ?, RTYPE = ?, SOBJ_KEY = ?, TOBJ_KEY = ?, ASSISDEV_KEY = ?, GOAL_KEY = ?, ACCEPTED = ?, DECLINED = ? , BHVPLN_KEY = ? WHERE RECOMEND_KEY = ?", RecommendConnection)
                daRecommend.UpdateCommand.Parameters.Add("@TITLE", OdbcType.Char)
                daRecommend.UpdateCommand.Parameters(0).SourceColumn = "TITLE"
                daRecommend.UpdateCommand.Parameters.Add("@STATUS", OdbcType.Char)
                daRecommend.UpdateCommand.Parameters(1).SourceColumn = "STATUS"
                daRecommend.UpdateCommand.Parameters.Add("@RTYPE", OdbcType.Char)
                daRecommend.UpdateCommand.Parameters(2).SourceColumn = "RTYPE"
                daRecommend.UpdateCommand.Parameters.Add("@SOBJ_KEY", OdbcType.Int)
                daRecommend.UpdateCommand.Parameters(3).SourceColumn = "SOBJ_KEY"
                daRecommend.UpdateCommand.Parameters.Add("@TOBJ_KEY", OdbcType.Int)
                daRecommend.UpdateCommand.Parameters(4).SourceColumn = "TOBJ_KEY"
                daRecommend.UpdateCommand.Parameters.Add("@ASSISDEV_KEY", OdbcType.Int)
                daRecommend.UpdateCommand.Parameters(5).SourceColumn = "ASSISDEV_KEY"
                daRecommend.UpdateCommand.Parameters.Add("@GOAL_KEY", OdbcType.Int)
                daRecommend.UpdateCommand.Parameters(6).SourceColumn = "GOAL_KEY"
                daRecommend.UpdateCommand.Parameters.Add("@ACCEPTED", OdbcType.Bit)
                daRecommend.UpdateCommand.Parameters(7).SourceColumn = "ACCEPTED"
                daRecommend.UpdateCommand.Parameters.Add("@DECLINED", OdbcType.Bit)
                daRecommend.UpdateCommand.Parameters(8).SourceColumn = "DECLINED"
                daRecommend.UpdateCommand.Parameters.Add("@BHVPLN_KEY", OdbcType.Int)
                daRecommend.UpdateCommand.Parameters(9).SourceColumn = "BHVPLN_KEY"
                daRecommend.UpdateCommand.Parameters.Add("@RECOMEND_KEY", OdbcType.Int)
                daRecommend.UpdateCommand.Parameters(10).SourceColumn = "RECOMEND_KEY"
                daRecommend.UpdateCommand.Transaction = daRecommend.InsertCommand.Transaction
            End Try
            Try
                daRecommend.DeleteCommand = cb.GetDeleteCommand
            Catch ex2 As Exception
                daRecommend.DeleteCommand = New OdbcCommand("DELETE RECOMMENDATIONS WHERE recomend_key = ?", RecommendConnection)
                daRecommend.DeleteCommand.Parameters.Add("@RECOMEND_KEY", OdbcType.Int)
                daRecommend.DeleteCommand.Parameters(0).Value = "RECOMEND_KEY"
                daRecommend.DeleteCommand.Transaction = daRecommend.InsertCommand.Transaction
            End Try

            ' 0. recommendations.title,
            ' 1. recommendations.status,
            ' 2. rtype,
            'case when tobj_key>0 then rtrim(objectiv.objno)+' '+objectiv.progtitle when sobj_key>0 then rtrim(servobj.objno)+' '+servobj.title when recommendations.assisdev_key>0 then assisdev.
            '  devicetype when recommendations.status='Behavior Plan' then rtrim(bhvplans.objno)+' '+bhvplans.title else ' ' end 
            ' 3. as number,"
            ' 4. recommendations.sobj_key,
            ' 5. recommendations.tobj_key,
            ' 6. recommendations.assisdev_key,
            ' 7. recommendations.goal_key,
            ' 8. recommendations.accepted,
            ' 9. recommendations.declined
            '10. ,0 as bhvpln_key,
            '11. recommendations.recom


        Catch ex As Exception
            MsgBox("Error: Unable to access Recommendations table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Recommendations")
        End Try


    End Sub
    Private Sub enabler(ByVal param As Boolean, ByRef WhichOne As String)
        Dim ctrl As Control
        Dim childCtrl As Control
        With oGoals
            If param Then
                ' ex 1:  true,Goals
                '       results: goals grid readonly false
                '                goals grid enabled true
                '                goals grid controls enabled true
                '                g1insert enabled true
                '                g1edit enabled true
                '                g1delete enabled true
                '                edit boxes enabled true
                '                recommend grid enabled read only true
                '                recommend grid enabled false
                '                recommend grid controls eabled false
                '                g2insert enabled = false
                '                g2edit enabled = false
                '                g2delete enabled = false
                '                .Gsel2.gOptions enabled = false
                '
                If WhichOne = "Goals" Then
                    .Gsel1.DataGrid.ReadOnly = False
                    .Gsel1.DataGrid.AllowNavigation = False
                    For Each ctrl In .Gsel1.DataGrid.Controls
                        ctrl.Enabled = True
                        If ctrl.HasChildren Then
                            For Each childCtrl In ctrl.Controls
                                childCtrl.Enabled = True
                            Next
                        End If
                        ctrl.BackColor = System.Drawing.Color.White
                        ctrl.ForeColor = System.Drawing.Color.Black
                    Next
                    .Gsel1.gInsert.Enabled = True
                    .Gsel1.gEdit.Enabled = True
                    .Gsel1.gDelete.Enabled = True
                    .Edit1.Enabled = True
                    .Edit2.Enabled = True
                    .Edit3.Enabled = True
                    .Edit1.ReadOnly = False
                    .Edit2.ReadOnly = False
                    .Edit3.ReadOnly = False
                    .Edit1.BackColor = ActiveBackColor
                    .Edit2.BackColor = ActiveBackColor
                    .Edit3.BackColor = ActiveBackColor
                    .Edit1.ForeColor = ActiveForeColor
                    .Edit2.ForeColor = ActiveForeColor
                    .Edit3.ForeColor = ActiveForeColor
                    .Gsel2.DataGrid.ReadOnly = True
                    .Gsel2.DataGrid.Enabled = False
                    For Each ctrl In .Gsel2.DataGrid.Controls
                        ctrl.Enabled = False
                        If ctrl.HasChildren Then
                            For Each childCtrl In ctrl.Controls
                                childCtrl.Enabled = False
                            Next
                        End If
                        ctrl.BackColor = System.Drawing.Color.White
                        ctrl.ForeColor = System.Drawing.Color.Black
                    Next
                    .Gsel2.gInsert.Enabled = False
                    .Gsel2.gEdit.Enabled = False
                    .Gsel2.gDelete.Enabled = False
                    .Gsel2.gOptions.Enabled = False
                End If
                ' ex 2:  true,Recommend
                '       results: goals grid readonly true
                '                goals grid enabled false
                '                goals grid controls enabled flase
                '                g1insert enabled false
                '                g1edit enabled false
                '                g1delete enabled false
                '                edit boxes enabled false
                '                recommend grid enabled read only false
                '                recommend grid enabled true
                '                recommend grid controls eabled true
                '                g2insert enabled = true
                '                g2edit enabled = true
                '                g2delete enabled = true
                '                .Gsel2.gOptions enabled = true
                '
                If WhichOne = "Recommend" Then
                    .Gsel1.DataGrid.ReadOnly = True
                    .Gsel1.DataGrid.Enabled = False
                    For Each ctrl In .Gsel1.DataGrid.Controls
                        ctrl.Enabled = False
                        If ctrl.HasChildren Then
                            For Each childCtrl In ctrl.Controls
                                childCtrl.Enabled = False
                            Next
                        End If
                        ctrl.BackColor = System.Drawing.Color.White
                        ctrl.ForeColor = System.Drawing.Color.Black
                    Next
                    .Gsel1.gInsert.Enabled = False
                    .Gsel1.gEdit.Enabled = False
                    .Gsel1.gDelete.Enabled = False
                    .Edit1.Enabled = True
                    .Edit2.Enabled = True
                    .Edit3.Enabled = True
                    .Edit1.ReadOnly = True
                    .Edit2.ReadOnly = True
                    .Edit3.ReadOnly = True
                    .Edit1.BackColor = DisabledBackColor
                    .Edit2.BackColor = DisabledBackColor
                    .Edit3.BackColor = DisabledBackColor
                    .Edit1.ForeColor = DisabledForeColor
                    .Edit2.ForeColor = DisabledForeColor
                    .Edit3.ForeColor = DisabledForeColor
                    .Gsel2.DataGrid.ReadOnly = False
                    .Gsel2.DataGrid.AllowNavigation = False
                    .Gsel2.DataGrid.Enabled = True
                    For Each ctrl In .Gsel2.DataGrid.Controls
                        ctrl.Enabled = True
                        If ctrl.HasChildren Then
                            For Each childCtrl In ctrl.Controls
                                childCtrl.Enabled = True
                            Next
                        End If
                        ctrl.BackColor = System.Drawing.Color.White
                        ctrl.ForeColor = System.Drawing.Color.Black
                        'If ctrl.Name = "RecommendNumber" Then
                        '    Dim z As Integer
                        '    If dsRecommend.Tables("Recommend").Rows(Me.Gsel2.DataGrid.CurrentRowIndex)(2).tolower.indexof(refertotrain.ToLower) > 0 Then 'lower(trim(.dataray(max(1,.list.listindex),3)))$lower(refertotrain)
                        '        'DirectCast(ctrl, ComboBox).DataSource = objchoice
                        '        DirectCast(ctrl, ComboBox).Items.Clear()
                        '        For z = 0 To objchoice.GetUpperBound(0)
                        '            DirectCast(ctrl, ComboBox).Items.Add(objchoice(z))
                        '        Next
                        '        For z = 0 To objchoice.GetUpperBound(0)
                        '            If dsRecommend.Tables("Recommend").Rows(Me.Gsel2.DataGrid.CurrentRowIndex)(3).tolower = objchoice(z).tolower Then
                        '                DirectCast(ctrl, ComboBox).SelectedIndex = z
                        '                Exit For
                        '            End If
                        '        Next
                        '    ElseIf dsRecommend.Tables("Recommend").Rows(Me.Gsel2.DataGrid.CurrentRowIndex)(2).tolower.indexof(refertoserv.ToLower) > 0 Then 'lower(trim(.dataray(max(1,.list.listindex),3)))$lower(refertoserv)
                        '        'DirectCast(ctrl, ComboBox).DataSource = servobjchoice
                        '        DirectCast(ctrl, ComboBox).Items.Clear()
                        '        For z = 0 To servobjchoice.GetUpperBound(0)
                        '            DirectCast(ctrl, ComboBox).Items.Add(servobjchoice(z))
                        '        Next
                        '        For z = 0 To servobjchoice.GetUpperBound(0)
                        '            If dsRecommend.Tables("Recommend").Rows(Me.Gsel2.DataGrid.CurrentRowIndex)(3).tolower = servobjchoice(z).tolower Then
                        '                DirectCast(ctrl, ComboBox).SelectedIndex = z
                        '                Exit For
                        '            End If
                        '        Next
                        '    ElseIf dsRecommend.Tables("Recommend").Rows(Me.Gsel2.DataGrid.CurrentRowIndex)(2).trim.tolower = "training" Then '.indexof(refertotrain.ToLower) > 0 Then 'lower(trim(.dataray(max(1,.list.listindex),3)))$lower(refertotrain)
                        '        'DirectCast(ctrl, ComboBox).DataSource = objchoice
                        '        DirectCast(ctrl, ComboBox).Items.Clear()
                        '        For z = 0 To objchoice.GetUpperBound(0)
                        '            DirectCast(ctrl, ComboBox).Items.Add(objchoice(z))
                        '        Next
                        '        For z = 0 To objchoice.GetUpperBound(0)
                        '            If dsRecommend.Tables("Recommend").Rows(Me.Gsel2.DataGrid.CurrentRowIndex)(3).tolower = objchoice(z).tolower Then
                        '                DirectCast(ctrl, ComboBox).SelectedIndex = z
                        '                Exit For
                        '            End If
                        '        Next
                        '    ElseIf dsRecommend.Tables("Recommend").Rows(Me.Gsel2.DataGrid.CurrentRowIndex)(2).trim.tolower = "service" Then '.indexof(refertoserv.ToLower) > 0 Then 'lower(trim(.dataray(max(1,.list.listindex),3)))$lower(refertoserv)
                        '        'DirectCast(ctrl, ComboBox).DataSource = servobjchoice
                        '        DirectCast(ctrl, ComboBox).Items.Clear()
                        '        For z = 0 To servobjchoice.GetUpperBound(0)
                        '            DirectCast(ctrl, ComboBox).Items.Add(servobjchoice(z))
                        '        Next
                        '        For z = 0 To servobjchoice.GetUpperBound(0)
                        '            If dsRecommend.Tables("Recommend").Rows(Me.Gsel2.DataGrid.CurrentRowIndex)(3).tolower = servobjchoice(z).tolower Then
                        '                DirectCast(ctrl, ComboBox).SelectedIndex = z
                        '                Exit For
                        '            End If
                        '        Next
                        '    ElseIf dsRecommend.Tables("Recommend").Rows(Me.Gsel2.DataGrid.CurrentRowIndex)(2) = "Assistive Device" Then
                        '        'DirectCast(ctrl, ComboBox).DataSource = assisdevchoice
                        '        DirectCast(ctrl, ComboBox).Items.Clear()
                        '        For z = 0 To assisdevchoice.GetUpperBound(0)
                        '            DirectCast(ctrl, ComboBox).Items.Add(assisdevchoice(z))
                        '        Next
                        '        For z = 0 To assisdevchoice.GetUpperBound(0)
                        '            If dsRecommend.Tables("Recommend").Rows(Me.Gsel2.DataGrid.CurrentRowIndex)(3).tolower = assisdevchoice(z).tolower Then
                        '                DirectCast(ctrl, ComboBox).SelectedIndex = z
                        '                Exit For
                        '            End If
                        '        Next
                        '    ElseIf dsRecommend.Tables("Recommend").Rows(Me.Gsel2.DataGrid.CurrentRowIndex)(2) = "Behavior Plan" Then
                        '        'DirectCast(ctrl, ComboBox).DataSource = behaviorplanchoice
                        '        DirectCast(ctrl, ComboBox).Items.Clear()
                        '        For z = 0 To behaviorplanchoice.GetUpperBound(0)
                        '            DirectCast(ctrl, ComboBox).Items.Add(behaviorplanchoice(z))
                        '        Next
                        '        For z = 0 To behaviorplanchoice.GetUpperBound(0)
                        '            If dsRecommend.Tables("Recommend").Rows(Me.Gsel2.DataGrid.CurrentRowIndex)(3).tolower = behaviorplanchoice(z).tolower Then
                        '                DirectCast(ctrl, ComboBox).SelectedIndex = z
                        '                Exit For
                        '            End If
                        '        Next
                        '        'Else
                        '        '    DirectCast(ctrl, ComboBox).DataSource = ""
                        '    End If
                        'End If
                    Next
                    .Gsel2.gInsert.Enabled = True
                    .Gsel2.gEdit.Enabled = True
                    .Gsel2.gDelete.Enabled = True
                    .Gsel2.gOptions.Enabled = True
                End If
            Else
                ' ex 3:  false,None
                '       results: goals grid readonly false
                '                goals grid enabled true
                '                goals grid controls enabled true
                '                g1insert enabled true
                '                g1edit enabled true
                '                g1delete enabled true
                '                edit boxes enabled true
                '                recommend grid enabled read only true
                '                recommend grid enabled false
                '                recommend grid controls eabled false
                '                g2insert enabled = true
                '                g2edit enabled = true
                '                g2delete enabled = true
                '                .Gsel2.gOptions enabled = true
                '
                .Gsel1.DataGrid.ReadOnly = True
                .Gsel1.DataGrid.AllowNavigation = True
                .Gsel1.DataGrid.Enabled = True
                For Each ctrl In .Gsel1.DataGrid.Controls
                    ctrl.Enabled = False
                    If ctrl.HasChildren Then
                        For Each childCtrl In ctrl.Controls
                            childCtrl.Enabled = False
                        Next
                    End If
                    ctrl.BackColor = System.Drawing.Color.White
                    ctrl.ForeColor = System.Drawing.Color.Black
                Next
                .Gsel1.gInsert.Enabled = True
                .Gsel1.gEdit.Enabled = True
                .Gsel1.gDelete.Enabled = True
                .Edit1.Enabled = True
                .Edit2.Enabled = True
                .Edit3.Enabled = True
                .Edit1.ReadOnly = True
                .Edit2.ReadOnly = True
                .Edit3.ReadOnly = True
                .Edit1.BackColor = DisabledBackColor
                .Edit2.BackColor = DisabledBackColor
                .Edit3.BackColor = DisabledBackColor
                .Edit1.ForeColor = DisabledForeColor
                .Edit2.ForeColor = DisabledForeColor
                .Edit3.ForeColor = DisabledForeColor
                .Gsel2.DataGrid.ReadOnly = True
                .Gsel2.DataGrid.AllowNavigation = True
                .Gsel2.DataGrid.Enabled = True
                For Each ctrl In .Gsel2.DataGrid.Controls
                    ctrl.Enabled = False
                    If ctrl.HasChildren Then
                        For Each childCtrl In ctrl.Controls
                            childCtrl.Enabled = False
                        Next
                    End If
                    ctrl.BackColor = System.Drawing.Color.White
                    ctrl.ForeColor = System.Drawing.Color.Black
                Next
                .Gsel2.gInsert.Enabled = True
                .Gsel2.gEdit.Enabled = True
                .Gsel2.gDelete.Enabled = True
                .Gsel2.gOptions.Enabled = True
            End If
        End With
    End Sub
    Private Function GetGoalConnection() As OdbcConnection
        Try
            GoalConnection.Open()
            GoalCmd = GoalConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return GoalConnection
    End Function
    Private Function GetRecommendConnection() As OdbcConnection
        Try
            RecommendConnection.Open()
            RecommendCmd = RecommendConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return RecommendConnection
    End Function
    Private Sub PerformLogicBindings()
        With oGoals
            AddHandler .GSel1.DataGrid.CurrentCellChanged, AddressOf ActionOn_Gsel1_DataGrid_CurrentCellChanged
            AddHandler .btnApply.Click, AddressOf ActionOn_Apply_Click
            AddHandler .btnOK.Click, AddressOf ActionOn_Ok_Click
            AddHandler .btnCancel.Click, AddressOf ActionOn_Cancel_Click
            AddHandler .GSel1.gInsert.Click, AddressOf ActionOn_Gsel1_Insert_Click
            AddHandler .GSel1.gOK.Click, AddressOf ActionOn_Gsel1_Ok_Click
            AddHandler .GSel1.gEdit.Click, AddressOf ActionOn_Gsel1_Edit_Click
            AddHandler .GSel1.gCancel.Click, AddressOf ActionOn_Gsel1_Cancel_Click
            AddHandler .GSel1.gDelete.Click, AddressOf ActionOn_Gsel1_Delete_Click
            AddHandler .GSel2.gInsert.Click, AddressOf ActionOn_Gsel2_Insert_Click
            AddHandler .GSel2.gOK.Click, AddressOf ActionOn_Gsel2_OK_Click
            AddHandler .GSel2.gEdit.Click, AddressOf ActionOn_Gsel2_Edit_Click
            AddHandler .GSel2.gCancel.Click, AddressOf ActionOn_Gsel2_Cancel_Click
            AddHandler .GSel2.gDelete.Click, AddressOf ActionOn_Gsel2_Delete_Click
            AddHandler .GSel2.gOptions.Click, AddressOf ActionOn_Gsel2_Options_Click
            AddHandler .GSel2.DataGrid.CurrentCellChanged, AddressOf ActionOn_Gsel2_DataGrid_CurrentCellChanged
            AddHandler .Edit1.GotFocus, AddressOf ActionOn_Edit1_GotFocus
            AddHandler .Edit2.GotFocus, AddressOf ActionOn_Edit2_GotFocus
            AddHandler .Edit3.GotFocus, AddressOf ActionOn_Edit3_GotFocus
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
            AddHandler .GSel2.gOptions.GotFocus, AddressOf ActionDisableSpellChkr

        End With 'oGoals
    End Sub
    Friend Sub ActionOn_Gsel1_DataGrid_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs)

        oGoals.BindingContext(dsRecommend.Tables("Recommend")).EndCurrentEdit()
        daRecommend.Update(dsRecommend.Tables("Recommend"))
        dsRecommend.Clear()
        LoadRecommendData()
        Dim ctrl As Control
        Dim z As Integer
        For Each ctrl In oGoals.GSel1.DataGrid.Controls
            If ctrl.Name = "GoalPrio" Then
                For z = 0 To PriorityRay.GetUpperBound(0)
                    If dsGoals.Tables("Goals").Rows(oGoals.GSel1.DataGrid.CurrentRowIndex)(5).tolower = PriorityRay(z).ToLower Then
                        'Dim tc As ComboBox
                        'tc = DirectCast(ctrl, ComboBox)
                        'tc.SelectedIndex = 0
                        'tc.SelectedIndex = 1
                        'tc.SelectedIndex = z
                        'tc = Nothing
                        DirectCast(ctrl, ComboBox).SelectedIndex = z
                        Exit For
                    End If
                Next
            End If
        Next

    End Sub 'ActionOnDataGrid1_CurrentCellChanged

    Friend Sub ActionOn_Apply_Click(ByVal sender As Object, ByVal e As System.EventArgs)
        Try
            ' commit recommendations
            With oGoals
                .BindingContext(dsRecommend.Tables("Recommend")).EndCurrentEdit()
                RecommendTrans.Commit()
                RecommendTransCommitted = True
                dsRecommend.Tables("Recommend").Rows(.GSel2.DataGrid.CurrentRowIndex).AcceptChanges()
                dropconn(RecommendConnection)
                ' commit goals
                .BindingContext(dsGoals.Tables("goals")).EndCurrentEdit()
                GoalTrans.Commit()
                GoalTransCommitted = True
                dsGoals.Tables("goals").Rows(.GSel1.DataGrid.CurrentRowIndex).AcceptChanges()
                dropconn(GoalConnection)
                DataReload = True
                dsGoals.Clear()
                ' reload data
                LoadGoalData()
                dsRecommend.Clear()
                LoadRecommendData()
                DataReload = False
            End With 'oGoals
        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try

    End Sub 'ActionOnApplyClick

    Friend Sub ActionOn_Ok_Click(ByVal sender As Object, ByVal e As System.EventArgs)
        Try
            ' commit recommendations
            With oGoals
                AddHandler .btnOK.Click, AddressOf ActionOn_Ok_Click
                .BindingContext(dsRecommend.Tables("Recommend")).EndCurrentEdit()
                RecommendTrans.Commit()
                RecommendTransCommitted = True
                dsRecommend.Tables("Recommend").Rows(.GSel2.DataGrid.CurrentRowIndex).AcceptChanges()
                dropconn(RecommendConnection)
                ' commit goals
                .BindingContext(dsGoals.Tables("goals")).EndCurrentEdit()
                GoalTrans.Commit()
                GoalTransCommitted = True
                dsGoals.Tables("goals").Rows(.GSel1.DataGrid.CurrentRowIndex).AcceptChanges()
                dropconn(GoalConnection)
            End With 'oGoals
        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        DataReload = True
        dsGoals.Clear()
        dsGoals.Dispose()
        dsGoals = Nothing
        daGoals.Dispose()
        daGoals = Nothing
        dsRecommend.Clear()
        dsRecommend.Dispose()
        dsRecommend = Nothing
        daRecommend.Dispose()
        daRecommend = Nothing
        DataReload = False

    End Sub 'ActionOnOkClick

    Friend Sub ActionOn_Cancel_Click(ByVal sender As Object, ByVal e As System.EventArgs)

        GoalTrans.Rollback()
        RecommendTrans.Rollback()
        DataReload = True
        dsGoals.Clear()
        dsGoals.Dispose()
        dsGoals = Nothing
        daGoals.Dispose()
        daGoals = Nothing
        dsRecommend.Clear()
        dsRecommend.Dispose()
        dsRecommend = Nothing
        daRecommend.Dispose()
        daRecommend = Nothing
        DataReload = False

    End Sub 'ActionOnCancelClick
    Friend Sub ActionOn_Gsel1_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        inedit = 0

        With oGoals
            Try
                .BindingContext(dsGoals.Tables("Goals")).EndCurrentEdit()
                .BindingContext(dsGoals.Tables("Goals")).Position = .BindingContext(dsGoals.Tables("Goals")).Count - 1
                .BindingContext(dsGoals.Tables("Goals")).AddNew()
                .BindingContext(dsGoals.Tables("Goals")).Position = .BindingContext(dsGoals.Tables("Goals")).Count - 1
                'dsGoals.Tables("Goals").Rows(DataGrid1.CurrentRowIndex)(2) = Now
                'dsGoals.Tables("Goals").Rows(DataGrid1.CurrentRowIndex)(3) = Now
                'dsGoals.Tables("Goals").Rows(DataGrid1.CurrentRowIndex)(4) = #1/1/1900#
                dsGoals.Tables("Goals").Rows(.BindingContext(dsGoals.Tables("Goals")).Position)(0) = ""
                dsGoals.Tables("Goals").Rows(.BindingContext(dsGoals.Tables("Goals")).Position)(1) = ""
                dsGoals.Tables("Goals").Rows(.BindingContext(dsGoals.Tables("Goals")).Position)(2) = Now
                dsGoals.Tables("Goals").Rows(.BindingContext(dsGoals.Tables("Goals")).Position)(3) = Now
                dsGoals.Tables("Goals").Rows(.BindingContext(dsGoals.Tables("Goals")).Position)(4) = #1/1/1900#
                dsGoals.Tables("Goals").Rows(.BindingContext(dsGoals.Tables("Goals")).Position)(5) = ""
                dsGoals.Tables("Goals").Rows(.BindingContext(dsGoals.Tables("Goals")).Position)(6) = ""
                dsGoals.Tables("Goals").Rows(.BindingContext(dsGoals.Tables("Goals")).Position)(7) = ""
                dsGoals.Tables("Goals").Rows(.BindingContext(dsGoals.Tables("Goals")).Position)(8) = ""
                dsGoals.Tables("Goals").Rows(.BindingContext(dsGoals.Tables("Goals")).Position)(9) = -1
                .GSel1.DataGrid.Refresh()
                .GSel1.DataGrid.CurrentRowIndex = .BindingContext(dsGoals.Tables("Goals")).Count - 1
                .Refresh()
                dsGoals.Tables("Goals").Rows(.GSel1.DataGrid.CurrentRowIndex)(9) = GetaKey("Goals")
            Catch ex As Exception

            End Try
            enabler(True, "Goals")
            .GSel1.gDelete.Visible = False
            .GSel1.gInsert.Visible = False
            .GSel1.gEdit.Visible = False
            .GSel1.gOK.Visible = True
            .GSel1.gCancel.Visible = True
        End With 'oGoals

    End Sub 'ActionOn_g1Insert_Click

    Friend Sub ActionOn_Gsel1_Ok_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oGoals
            If "" <> dsGoals.Tables("Goals").Rows(.GSel1.DataGrid.CurrentRowIndex)(0).trim And "" <> dsGoals.Tables("Goals").Rows(.GSel1.DataGrid.CurrentRowIndex)(1).trim Then
                dsGoals.Tables("Goals").Rows(.GSel1.DataGrid.CurrentRowIndex).EndEdit()
                daGoals.Update(dsGoals.Tables("Goals"))
                .GSel1.gDelete.Visible = permitted("Goals", "Delete")
                .GSel1.gInsert.Visible = permitted("Goals", "Insert")
                .GSel1.gEdit.Visible = permitted("Goals", "Update")
                .GSel1.gOK.Visible = False
                .GSel1.gCancel.Visible = False
                enabler(False, "None")
                inedit = 1
            Else
                Dim usersaid As MsgBoxResult
                usersaid = MsgBox("The Goal number and Title fields must be filled out" + Chr(13) + "in order to insert this record into the database." + Chr(13) + "Click OK to try again." + Chr(13) + "Click Cancel to abandon.", MsgBoxStyle.Exclamation + MsgBoxStyle.OkCancel)
                If usersaid = vbCancel Then
                    ActionOn_Gsel1_Cancel_Click(sender, e)
                End If
            End If
        End With 'oGoals

    End Sub 'ActionOn_g1Ok_Click

    Friend Sub ActionOn_Gsel1_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oGoals
            dsGoals.Tables("Goals").Rows(.GSel1.DataGrid.CurrentRowIndex).BeginEdit()
            enabler(True, "Goals")
            .GSel2.DataGrid.Enabled = False
            .GSel1.gDelete.Visible = False
            .GSel1.gInsert.Visible = False
            .GSel1.gEdit.Visible = False
            .GSel1.gOK.Visible = True
            .GSel1.gCancel.Visible = True
            inedit = 1
        End With 'oGoals

    End Sub 'ActionOn_g1Edit_Click

    Friend Sub ActionOn_Gsel1_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oGoals
            .BindingContext(dsGoals.Tables("Goals")).CancelCurrentEdit()
            dsGoals.Tables("Goals").Rows(.GSel1.DataGrid.CurrentRowIndex).RejectChanges()
            If inedit Then
                dsGoals.Tables("Goals").Rows(.GSel1.DataGrid.CurrentRowIndex).CancelEdit()
            Else
                .BindingContext(dsGoals.Tables("Goals")).RemoveAt(.GSel1.DataGrid.CurrentRowIndex)
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel1.DataGrid.DataSource, .GSel1.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel1.DataGrid.Refresh()
            .GSel1.gDelete.Visible = permitted("Goals", "Delete")
            .GSel1.gInsert.Visible = permitted("Goals", "Insert")
            .GSel1.gEdit.Visible = permitted("Goals", "Update")
            .GSel1.gOK.Visible = False
            .GSel1.gCancel.Visible = False
            enabler(False, "None")
            inedit = 0
        End With 'oGoals

    End Sub 'ActionOn_g1Cancel_Click

    Friend Sub ActionOn_Gsel1_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        oGoals.BindingContext(dsGoals.Tables("Goals")).RemoveAt(oGoals.GSel1.DataGrid.CurrentRowIndex)

    End Sub 'ActionOn_g1Delete_Click

    Friend Sub ActionOn_Gsel2_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        inedit = 0

        With oGoals
            Try
                .BindingContext(dsRecommend.Tables("Recommend")).EndCurrentEdit()
                .BindingContext(dsRecommend.Tables("Recommend")).Position = .BindingContext(dsRecommend.Tables("Recommend")).Count - 1
                .BindingContext(dsRecommend.Tables("Recommend")).AddNew()
                .BindingContext(dsRecommend.Tables("Recommend")).Position = .BindingContext(dsRecommend.Tables("Recommend")).Count - 1
                Dim NewRowDex As Integer = .BindingContext(dsRecommend.Tables("Recommend")).Position
                dsRecommend.Tables(0).Rows(NewRowDex)(0) = "" ' 0. recommendations.title,
                dsRecommend.Tables(0).Rows(NewRowDex)(1) = "" ' 1. recommendations.status,
                dsRecommend.Tables(0).Rows(NewRowDex)(2) = "" ' 2. rtype,
                dsRecommend.Tables(0).Rows(NewRowDex)(3) = "" 'case when tobj_key>0 then rtrim(objectiv.objno)+' '+objectiv.progtitle when sobj_key>0 then rtrim(servobj.objno)+' '+servobj.title when recommendations.assisdev_key>0 then assisdev.
                '  devicetype when recommendations.status='Behavior Plan' then rtrim(bhvplans.objno)+' '+bhvplans.title else ' ' end 
                ' 3. as number,"
                dsRecommend.Tables(0).Rows(NewRowDex)(4) = 0 ' 4. recommendations.sobj_key,
                dsRecommend.Tables(0).Rows(NewRowDex)(5) = 0 ' 5. recommendations.tobj_key,
                dsRecommend.Tables(0).Rows(NewRowDex)(6) = 0 ' 6. recommendations.assisdev_key,
                dsRecommend.Tables(0).Rows(NewRowDex)(7) = 0 ' 7. recommendations.goal_key,
                dsRecommend.Tables(0).Rows(NewRowDex)(8) = False ' 8. recommendations.accepted,
                dsRecommend.Tables(0).Rows(NewRowDex)(9) = False ' 9. recommendations.declined
                dsRecommend.Tables(0).Rows(NewRowDex)(10) = 0 '10. ,0 as bhvpln_key,
                dsRecommend.Tables(0).Rows(NewRowDex)(11) = -1 '11. recommendations.recommend_key

                .GSel2.DataGrid.Refresh()
                .GSel2.DataGrid.CurrentRowIndex = .BindingContext(dsRecommend.Tables("Recommend")).Count - 1
                .Refresh()
                dsRecommend.Tables("Recommend").Rows(.GSel2.DataGrid.CurrentRowIndex)(11) = GetaKey("recommendations")
            Catch ex As Exception

            End Try
            enabler(True, "Recommend")
            .GSel2.gDelete.Visible = False
            .Gsel2.gOptions.Visible = False
            .GSel2.gInsert.Visible = False
            .GSel2.gEdit.Visible = False
            .GSel2.gOK.Visible = True
            .GSel2.gCancel.Visible = True
        End With 'oGoals

    End Sub 'ActionOn_g2Insert_Click

    Friend Sub ActionOn_Gsel2_OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oGoals
            If "" <> dsRecommend.Tables("Recommend").Rows(.GSel2.DataGrid.CurrentRowIndex)(0).trim And "" <> dsRecommend.Tables("Recommend").Rows(.GSel2.DataGrid.CurrentRowIndex)(1).trim Then
                dsRecommend.Tables("Recommend").Rows(.GSel2.DataGrid.CurrentRowIndex).EndEdit()
                daRecommend.Update(dsRecommend.Tables("Recommend"))
                .GSel2.gDelete.Visible = False
                .Gsel2.gOptions.Visible = False
                .GSel2.gInsert.Visible = False
                .GSel2.gEdit.Visible = False
                .GSel2.gOK.Visible = True
                .GSel2.gCancel.Visible = True
                enabler(False, "None")
                inedit = 1
            Else
                Dim usersaid As MsgBoxResult
                usersaid = MsgBox("We cannot enter a blank record into the database." + Chr(13) + "Click OK to try again." + Chr(13) + "Click Cancel to abandon.", MsgBoxStyle.Exclamation + MsgBoxStyle.OkCancel)
                If usersaid = 2 Then
                    ActionOn_Gsel2_Cancel_Click(sender, e)
                End If
            End If
        End With 'oGoals

    End Sub 'ActionOn_g2OK_Click

    Friend Sub ActionOn_Gsel2_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oGoals
            .BindingContext(dsRecommend.Tables("Recommend")).CancelCurrentEdit()
            dsRecommend.Tables("Recommend").Rows(.GSel2.DataGrid.CurrentRowIndex).RejectChanges()
            If inedit Then
                dsRecommend.Tables("Recommend").Rows(.GSel2.DataGrid.CurrentRowIndex).CancelEdit()
            Else
                .BindingContext(dsRecommend.Tables("Recommend")).RemoveAt(.GSel2.DataGrid.CurrentRowIndex)
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel2.DataGrid.DataSource, .GSel2.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel2.DataGrid.Refresh()
            .GSel2.gDelete.Visible = permitted("Recommendations", "Delete")
            .Gsel2.gOptions.Visible = True
            .GSel2.gInsert.Visible = permitted("Recommendations", "Insert")
            .GSel2.gEdit.Visible = permitted("Recommendations", "Update")
            .GSel2.gOK.Visible = False
            .GSel2.gCancel.Visible = False
        End With 'oGoals

        enabler(False, "None")
        inedit = 0

    End Sub 'ActionOn_g2Cancel_Click

    Friend Sub ActionOn_Gsel2_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        'stashcurrentrow()
        With oGoals
            dsRecommend.Tables("Recommend").Rows(.GSel2.DataGrid.CurrentRowIndex).BeginEdit()
            enabler(True, "Recommend")
            .GSel2.gDelete.Visible = permitted("Recommendations", "Delete")
            .Gsel2.gOptions.Visible = True
            .GSel2.gInsert.Visible = permitted("Recommendations", "Insert")
            .GSel2.gEdit.Visible = permitted("Recommendations", "Update")
            .GSel2.gOK.Visible = False
            .GSel2.gCancel.Visible = False
        End With 'oGoals

        inedit = 1

    End Sub 'ActionOn_g2Edit_Click
    Friend Sub ActionOn_Gsel2_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        oGoals.BindingContext(dsRecommend.Tables("Recommend")).RemoveAt(oGoals.GSel2.DataGrid.CurrentRowIndex)

    End Sub 'ActionOn_g2Delete_Click

    Friend Sub ActionOn_Gsel2_Options_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        'MsgBox("You didn't really expect this to work at this time, Did You??", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Yea,...Sure!")
        With oGoals
            '????? observe=.t.
            Dim tstStr As String
            tstStr = dsRecommend.Tables(0).Rows(Math.Max(1, .GSel2.DataGrid.CurrentRowIndex))(2).tolower.trim

            If tstStr.Contains(ReferToTrain.ToLower) Then
                Dim TrainobjForm As New PPSmain.TrainObj
                TrainobjForm.ShowDialog()
                TrainobjForm.Dispose()

            ElseIf tstStr.Contains(ReferToServ.ToLower) Then
                Dim ServobjForm As New PPSmain.ServObj
                ServobjForm.ShowDialog()
                ServobjForm.Dispose()

            ElseIf tstStr = "assistive device" Then
                CliScresPage = "AssisDev"
                Dim CliInfoForm As New CliScres
                CliInfoForm.ShowDialog()
                CliInfoForm.Dispose()

            ElseIf tstStr = "behavior" Then
                Dim BehaviorForm As New BhvPlan
                BehaviorForm.ShowDialog()
                BehaviorForm.Dispose()

            End If
        End With 'oGoals

    End Sub 'ActionOn_.Gsel2.gOptions_Click
    Public Sub makerays()
        PriorityRay(0) = "Non-Negotiable"
        PriorityRay(1) = "Highly Desirable"
        PriorityRay(2) = "Strong Preference"

        StatusRay(0) = "Draft"
        StatusRay(1) = "Declined"
        StatusRay(2) = "Current"
        StatusRay(3) = "Completed"
        StatusRay(4) = "Ongoing"
        StatusRay(5) = "Future"

        rtyperay(0) = ReferToTrain
        rtyperay(1) = ReferToServ
        rtyperay(2) = "Assistive Device"
        rtyperay(3) = "Behavior Plan"
        rtyperay(4) = "Approach/Strategy"
        rtyperay(5) = "Risk Factor"
        rtyperay(6) = "Alert"
        rtyperay(7) = ""

        Dim tmpConn As New OdbcConnection(strconn)
        Dim tmpCmd As OdbcCommand
        Try
            tmpConn.Open()
            tmpCmd = tmpConn.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try

        Dim daRayItems As New OdbcDataAdapter
        Dim dsRayItems As New DataSet
        Dim stbl, prv As String
        Dim foundtbl As Integer
        Dim x, z As Integer
        tmpCmd.CommandText = "select rtrim(servobj.objno)+' '+rtrim(servobj.title) as objtitle,objno,title,servobj_key from servobj where plan_key<=0 and completed='01/01/1900' and client_key=" + openclikey.ToString.Trim
        daRayItems.SelectCommand = tmpCmd
        Try
            daRayItems.Fill(dsRayItems, "ServObj")
        Catch ex As Exception
            MsgBox("Error: Unable to select from Servobj for client_key = " & openclikey.ToString.Trim & ": " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select ServObj")
        End Try
        If dsRayItems.Tables("ServObj").Rows.Count > 0 Then '.not.oServobj.eof Then
            ReDim allservobj(dsRayItems.Tables("ServObj").Rows.Count - 1)
            For x = 0 To allservobj.GetUpperBound(0)
                allservobj(x).ObjNo = ""
                allservobj(x).ObjTitle = ""
                allservobj(x).Title = ""
                allservobj(x).ServObj_key = 0
            Next
            Dim ServObjRow As DataRow
            x = 0
            Dim found As Boolean
            For Each ServObjRow In dsRayItems.Tables("ServObj").Rows 'Do While .not.oServobj.eof
                found = False
                For z = 0 To allservobj.GetUpperBound(0)
                    If allservobj(z).ObjNo = ServObjRow("objno").trim Then ' oServobj.fields("objno").value) = 0 Then
                        found = True
                        Exit For
                    End If
                Next
                If Not found Then
                    allservobj(x).ObjTitle = ServObjRow("objtitle").trim
                    allservobj(x).ObjNo = ServObjRow("objno").trim
                    allservobj(x).Title = ServObjRow("title").trim
                    allservobj(x).ServObj_key = ServObjRow("servobj_key")
                    x = x + 1
                End If
            Next
        Else
            allservobj(x).ObjNo = ""
            allservobj(x).ObjTitle = ""
            allservobj(x).Title = ""
            allservobj(x).ServObj_key = 0
        End If

        tmpCmd.CommandText = "select objno,servobj_key from servobj where plan_key<=0 and client_key=" + openclikey.ToString.Trim
        daRayItems.SelectCommand = tmpCmd
        Try
            daRayItems.Fill(dsRayItems, "ServObj2")
        Catch ex As Exception
            MsgBox("Error: Unable to select from Servobj for client_key = " & openclikey.ToString.Trim & " and plan_key<=0 : " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select ServObj")
        End Try
        If dsRayItems.Tables("ServObj2").Rows.Count > 0 Then '.not.oServobj.eof Then
            ReDim allservobj2(dsRayItems.Tables("ServObj2").Rows.Count - 1)
            For x = 0 To allservobj.GetUpperBound(0)
                allservobj2(x).ObjNo = ""
                allservobj2(x).ServObj_key = 0
            Next
            Dim ServObj2Row As DataRow
            x = 0
            Dim found As Boolean
            For Each ServObj2Row In dsRayItems.Tables("ServObj2").Rows 'Do While .not.oServobj.eof
                found = False
                For z = 0 To allservobj2.GetUpperBound(0)
                    If allservobj2(z).ObjNo = ServObj2Row("objno").trim Then ' oServobj.fields("objno").value) = 0 Then
                        found = True
                        Exit For
                    End If
                Next
                If Not found Then
                    allservobj2(x).ObjNo = ServObj2Row("objno").trim
                    allservobj2(x).ServObj_key = ServObj2Row("servobj_key")
                    x = x + 1
                End If
            Next
        Else
            allservobj2(x).ObjNo = ""
            allservobj2(x).ServObj_key = 0
        End If

        tmpCmd.CommandText = "select rtrim(objectiv.objno)+' '+rtrim(objectiv.progtitle) as tobjtitle,objno,progtitle,obj_key from objectiv where completed='01/01/1900' and client_key=" + openclikey.ToString.Trim
        daRayItems.SelectCommand = tmpCmd
        Try
            daRayItems.Fill(dsRayItems, "TrainObj")
        Catch ex As Exception
            MsgBox("Error: Unable to select from objectiv for client_key = " & openclikey.ToString.Trim & " : " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select objectiv")
        End Try
        If dsRayItems.Tables("TrainObj").Rows.Count > 0 Then '.not.oTrainobj.eof Then
            ReDim alltobj(dsRayItems.Tables("TrainObj").Rows.Count - 1)
            Dim TrainObjRow As DataRow
            x = 0
            For Each TrainObjRow In dsRayItems.Tables("TrainObj").Rows 'Do While .not.oTrainobj.eof
                alltobj(x).TobjTitle = TrainObjRow("tobjtitle").trim
                alltobj(x).ObjNo = TrainObjRow("objno").trim
                alltobj(x).ProgTitle = TrainObjRow("progtitle").trim
                alltobj(x).Obj_key = TrainObjRow("obj_key")
                x = x + 1
            Next
        Else
            alltobj(0).TobjTitle = ""
            alltobj(0).ObjNo = ""
            alltobj(0).ProgTitle = ""
            alltobj(0).Obj_key = 0
        End If

        tmpCmd.CommandText = "select objno,obj_key from objectiv where client_key=" + openclikey.ToString.Trim
        daRayItems.SelectCommand = tmpCmd
        Try
            daRayItems.Fill(dsRayItems, "TrainObj2")
        Catch ex As Exception
            MsgBox("Error: Unable to select from objectiv for client_key = " & openclikey.ToString.Trim & " : " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select objectiv")
        End Try
        If dsRayItems.Tables("TrainObj2").Rows.Count > 0 Then 'If .not.oTrainobj.eof Then
            ReDim alltobj2(dsRayItems.Tables("TrainObj2").Rows.Count - 1)
            Dim TrainObj2Row As DataRow
            z = 0
            For Each TrainObj2Row In dsRayItems.Tables("TrainObj2").Rows 'Do While .not.oTrainobj.eof
                alltobj2(z).ObjNo = TrainObj2Row("objno").trim
                alltobj2(z).Obj_key = TrainObj2Row("obj_key")
                z = z + 1
            Next
        Else
            alltobj2(0).ObjNo = ""
            alltobj2(0).Obj_key = 0
        End If

        tmpCmd.CommandText = "select devicetype,assisdev_key from assisdev where client_key=" + openclikey.ToString.Trim + "order by devicetype"
        daRayItems.SelectCommand = tmpCmd
        Try
            daRayItems.Fill(dsRayItems, "assisdev")
        Catch ex As Exception
            MsgBox("Error: Unable to select from assisdev for client_key = " & openclikey.ToString.Trim & " : " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select assisdev")
        End Try
        If dsRayItems.Tables("assisdev").Rows.Count > 0 Then 'If .not.oAssisDev.eof Then
            ReDim allassisdev(dsRayItems.Tables("assisdev").Rows.Count - 1)
            Dim AssisDevRow As DataRow
            z = 0
            For Each AssisDevRow In dsRayItems.Tables("assisdev").Rows 'Do While .not.oAssisDev.eof
                allassisdev(z).DeviceType = AssisDevRow("devicetype").trim
                allassisdev(z).AssisDev_key = AssisDevRow("assisdev_key")
                z = z + 1
            Next
        Else
            allassisdev(0).DeviceType = ""
            allassisdev(0).AssisDev_key = 0
        End If

        tmpCmd.CommandText = "select behavobjno,behavtitle from clients where client_key=" + openclikey.ToString.Trim
        daRayItems.SelectCommand = tmpCmd
        Try
            daRayItems.Fill(dsRayItems, "clients")
        Catch ex As Exception
            MsgBox("Error: Unable to select from Clients for client_key = " & openclikey.ToString.Trim & " : " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select clients")
        End Try
        If dsRayItems.Tables("clients").Rows.Count > 0 Then 'If .not.oCli.eof Then
            ReDim aBehaviorPlan(dsRayItems.Tables("clients").Rows.Count - 1)
            Dim ClientRow As DataRow
            For Each ClientRow In dsRayItems.Tables("clients").Rows
                aBehaviorPlan(0).Title = ClientRow("behavobjno").trim + " " + ClientRow("behavtitle").trim
                aBehaviorPlan(0).Choice = ClientRow("behavobjno").trim + " " + ClientRow("behavtitle").trim
            Next
        Else
            aBehaviorPlan(0).Title = ""
            aBehaviorPlan(0).Choice = ""
        End If
        If "" = aBehaviorPlan(0).Title.Trim Then
            bpdex = -1
        Else
            bpdex = 0
        End If
        ReDim Preserve aBehaviorPlan(bpdex + 2)
        aBehaviorPlan(0).Key = 0
        If multibhvplans Then
            tmpCmd.CommandText = "select objno,title, bhvpln_key from bhvplans where client_key=" + openclikey.ToString.Trim
            daRayItems.SelectCommand = tmpCmd
            Try
                daRayItems.Fill(dsRayItems, "bhvplans")
            Catch ex As Exception
                MsgBox("Error: Unable to select from bhvplans for client_key = " & openclikey.ToString.Trim & " : " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select bhvplans")
            End Try
            If dsRayItems.Tables("bhvplans").Rows.Count > 0 Then 'Do While .not.oBP.eof
                Dim bhvplansRow As DataRow
                'ReDim Preserve behaviorplantitle(behaviorplantitle.GetUpperBound(0) + (dsRayItems.Tables("bhvplans").Rows.Count - 1))
                'ReDim Preserve behaviorplankey(behaviorplankey.GetUpperBound(0) + (dsRayItems.Tables("bhvplans").Rows.Count - 1))
                'ReDim Preserve behaviorplanchoice(behaviorplanchoice.GetUpperBound(0) + dsRayItems.Tables("bhvplans").Rows.Count)
                ReDim Preserve aBehaviorPlan(aBehaviorPlan.GetUpperBound(0) + dsRayItems.Tables("bhvplans").Rows.Count)
                For Each bhvplansRow In dsRayItems.Tables("bhvplans").Rows
                    If Not bhvplansRow("objno").trim & " " & bhvplansRow("title").trim = aBehaviorPlan(0).Title.Trim Then
                        bpdex = bpdex + 1
                        aBehaviorPlan(bpdex).Title = bhvplansRow("objno").trim + " " + bhvplansRow("title").trim
                        aBehaviorPlan(bpdex).Title = bhvplansRow("bhvpln_key")
                        aBehaviorPlan(bpdex).Choice = bhvplansRow("objno").trim + " " + bhvplansRow("title").trim
                    Else
                        aBehaviorPlan(1).Key = bhvplansRow("bhvpln_key")
                    End If
                Next
            End If
        End If
        aBehaviorPlan(bpdex + 1).Choice = "Create"
        aBehaviorPlan(bpdex + 2).Choice = "None"

        If allservobj.GetUpperBound(0) > 0 Then
            ReDim servobjchoice(allservobj.GetUpperBound(0))
            For z = 0 To allservobj.GetUpperBound(0)
                servobjchoice(z) = allservobj(z).Title
            Next
        Else
            ReDim servobjchoice(0)
            servobjchoice(0) = ""
        End If
        ReDim Preserve servobjchoice(servobjchoice.GetUpperBound(0) + 2)
        servobjchoice(servobjchoice.GetUpperBound(0) - 1) = "Create"
        servobjchoice(servobjchoice.GetUpperBound(0)) = "None"

        If alltobj.GetUpperBound(0) > 0 Then
            ReDim objchoice(alltobj.GetUpperBound(0))
            For z = 0 To alltobj.GetUpperBound(0)
                objchoice(z) = alltobj(z).TobjTitle
            Next
        Else
            ReDim objchoice(0)
            objchoice(0) = ""
        End If
        ReDim Preserve objchoice(objchoice.GetUpperBound(0) + 2)
        objchoice(objchoice.GetUpperBound(0) - 1) = "Create"
        objchoice(objchoice.GetUpperBound(0)) = "None"

        If allassisdev.GetUpperBound(0) > 0 Then
            ReDim assisdevchoice(allassisdev.GetUpperBound(0) + 2)
            For z = 0 To allassisdev.GetUpperBound(0)
                assisdevchoice(z) = allassisdev(z).AssisDev_key
            Next
        Else
            ReDim assisdevchoice(0)
            assisdevchoice(0) = ""
        End If
        ReDim Preserve assisdevchoice(assisdevchoice.GetUpperBound(0) + 2)
        assisdevchoice(assisdevchoice.GetUpperBound(0) - 1) = "Create"
        assisdevchoice(assisdevchoice.GetUpperBound(0)) = "None"

        dropconn(tmpConn)
        dsRayItems.Clear()
        dsRayItems.Dispose()
        dsRayItems = Nothing
        daRayItems.Dispose()
        daRayItems = Nothing

    End Sub
    Private Sub postcreate()
        '        With thisform.gsel2
        '  do case
        '  case .textbox4.rowsource="objchoice"
        '                thisform.makerays()
        '    if vartype(fromgoalsnum)="N" .and. fromgoalsnum>0
        '                    newobjkey = fromgoalsnum
        '                    newobjelem = ascan(alltobj, newobjkey, 1, 0, 0, 15)
        '                    .textbox4.listindex = newobjelem
        '      .dataray[.list.listindex,5]=0
        '                    If newobjelem > 0 Then
        '        .dataray[.list.listindex,6]=alltobj[newobjelem,4]
        '                    Else
        '        .dataray[.list.listindex,6]=0
        '                    End If
        '      .dataray[.list.listindex,7]=0
        '      .dataray[.list.listindex,11]=0
        '                End If
        '                .textbox4.requery()
        '                .textbox4.refresh()
        '  case .textbox4.rowsource="servobjchoice"
        '                thisform.makerays()
        '    if vartype(fromgoalssonum)="N" .and. fromgoalssonum>0
        '                    newsobjkey = fromgoalssonum
        '                    newsobjelem = ascan(allservobj, newsobjkey, 1, 0, 0, 15)
        '                    .textbox4.listindex = newsobjelem
        '                    If newsobjelem > 0 Then
        '        .dataray[.list.listindex,5]=allservobj[newsobjelem,4]
        '                    Else
        '        .dataray[.list.listindex,5]=0
        '                    End If
        '      .dataray[.list.listindex,6]=0
        '      .dataray[.list.listindex,7]=0
        '      .dataray[.list.listindex,11]=0
        '                End If
        '                .textbox4.requery()
        '                .textbox4.refresh()
        '  case .textbox4.rowsource="assisdevchoice"
        '                thisform.makerays()
        '    if vartype(asdevnum)="N" .and. asdevnum>0
        '                    newsasdevkey = asdevnum
        '                    newsasdevelem = ascan(allassisdev, newsasdevkey, 1, 0, 0, 15)
        '                    .textbox4.listindex = newsasdevelem
        '      .dataray[.list.listindex,5]=0
        '      .dataray[.list.listindex,6]=0
        '                    If newsasdevelem > 0 Then
        '        .dataray[.list.listindex,7]=allassisdev[newsasdevelem,2]
        '                    Else
        '        .dataray[.list.listindex,7]=0
        '                    End If
        '      .dataray[.list.listindex,11]=0
        '                End If
        '                .textbox4.requery()
        '                .textbox4.refresh()
        '  case .textbox4.rowsource="behaviorplanchoice"
        '                thisform.makerays()
        '    if vartype(asdevnum)="N" .and. asdevnum>0
        '      .dataray[.list.listindex,5]=0
        '      .dataray[.list.listindex,6]=0
        '      .dataray[.list.listindex,7]=0
        '                End If
        '                .textbox4.requery()
        '                .textbox4.refresh()
        '                endcase()
        '                .textbox4.requery()
        '                .textbox4.refresh()
        '                .bok.setfocus()
        '                endwith()

        '*!*	  case .textbox4.rowsource="objchoice"
        '*!*	    thisform.makerays
        '*!*	    newobjkey=fromgoalsnum
        '*!*	    newobjelem=ascan(alltobj,newobjkey)
        '*!*	    if newobjelem>0
        '*!*	      *asubscript converts element number to row number of a 2 dimensional array
        '*!*	      newobjrow=asubscript(alltobj,newobjelem,1)
        '*!*	      .textbox4.listindex=newobjrow
        '*!*	      .dataray[.list.listindex,5]=0
        '*!*	      .dataray[.list.listindex,6]=alltobj[newobjrow,4]
        '*!*	      .dataray[.list.listindex,7]=0
        '*!*	    endif
        '*!*	    .textbox4.requery
        '*!*	    .textbox4.refresh
        '*!*	  case .textbox4.rowsource="servobjchoice"
        '*!*	    thisform.makerays
        '*!*	    newsobjkey=fromgoalssonum
        '*!*	    newsobjelem=ascan(allservobj,newsobjkey)
        '*!*	    if newsobjelem>0
        '*!*	      *asubscript converts element number to row number of a 2 dimensional array
        '*!*	      newsobjrow=asubscript(allservobj,newsobjelem,1)
        '*!*	      .textbox4.listindex=newsobjrow
        '*!*	      .dataray[.list.listindex,5]=allservobj[newsobjrow,4]
        '*!*	      .dataray[.list.listindex,6]=0
        '*!*	      .dataray[.list.listindex,7]=0
        '*!*	    endif
        '*!*	    .textbox4.requery
        '*!*	    .textbox4.refresh
        '*!*	  case .textbox4.rowsource="assisdevchoice"
        '*!*	    thisform.makerays
        '*!*	    newsasdevkey=asdevnum
        '*!*	    newsasdevelem=ascan(allassisdev,newsasdevkey)
        '*!*	    if newsasdevelem>0
        '*!*	      *asubscript converts element number to row number of a 2 dimensional array
        '*!*	      newsasdevrow=asubscript(allassisdev,newsasdevelem,1)
        '*!*	      .textbox4.listindex=newsasdevrow
        '*!*	      .dataray[.list.listindex,5]=0
        '*!*	      .dataray[.list.listindex,6]=0
        '*!*	      .dataray[.list.listindex,7]=allassisdev[newsasdevrow,2]
        '*!*	    endif
        '*!*	    .textbox4.requery
        '*!*	    .textbox4.refresh

    End Sub
    Friend Sub ActionOn_Gsel2_DataGrid_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs)

        Dim ctrl As Control
        Dim z As Integer

        With oGoals
            For Each ctrl In .GSel2.DataGrid.Controls
                'myDataCol10.ComboBox.DataSource = StatusRay
                If ctrl.Name = "RecomendStatus" Then '1
                    For z = 0 To StatusRay.GetUpperBound(0)
                        If dsRecommend.Tables("Recommend").Rows(.GSel2.DataGrid.CurrentRowIndex)(1).tolower.trim = StatusRay(z).ToLower.Trim Then
                            DirectCast(ctrl, ComboBox).SelectedIndex = z
                            Exit For
                        End If
                    Next
                ElseIf ctrl.Name = "RecommendType" Then '2
                    'myDataCol11.ComboBox.DataSource = rtyperay
                    For z = 0 To rtyperay.GetUpperBound(0)
                        If dsRecommend.Tables("Recommend").Rows(.GSel2.DataGrid.CurrentRowIndex)(2).tolower.trim = rtyperay(z).ToLower.Trim _
                        Or rtyperay(z).ToLower.IndexOf(dsRecommend.Tables("Recommend").Rows(.GSel2.DataGrid.CurrentRowIndex)(2).tolower.trim) >= 0 _
                        Then
                            DirectCast(ctrl, ComboBox).SelectedIndex = z
                            Exit For
                        End If
                    Next
                ElseIf ctrl.Name = "RecommendNumber" Then
                    If dsRecommend.Tables("Recommend").Rows(.GSel2.DataGrid.CurrentRowIndex)(2).tolower.indexof(ReferToTrain.ToLower) >= 0 Then 'lower(trim(.dataray(max(1,.list.listindex),3)))$lower(refertotrain)
                        'DirectCast(ctrl, ComboBox).DataSource = objchoice
                        DirectCast(ctrl, ComboBox).Items.Clear()
                        For z = 0 To objchoice.GetUpperBound(0)
                            DirectCast(ctrl, ComboBox).Items.Add(objchoice(z))
                        Next
                        For z = 0 To objchoice.GetUpperBound(0)
                            If dsRecommend.Tables("Recommend").Rows(.GSel2.DataGrid.CurrentRowIndex)(3).tolower = objchoice(z).ToLower Then
                                DirectCast(ctrl, ComboBox).SelectedIndex = z
                                Exit For
                            End If
                        Next
                    ElseIf dsRecommend.Tables("Recommend").Rows(.GSel2.DataGrid.CurrentRowIndex)(2).tolower.indexof(ReferToServ.ToLower) >= 0 Then 'lower(trim(.dataray(max(1,.list.listindex),3)))$lower(refertoserv)
                        'DirectCast(ctrl, ComboBox).DataSource = servobjchoice
                        DirectCast(ctrl, ComboBox).Items.Clear()
                        For z = 0 To servobjchoice.GetUpperBound(0)
                            DirectCast(ctrl, ComboBox).Items.Add(servobjchoice(z))
                        Next
                        For z = 0 To servobjchoice.GetUpperBound(0)
                            If dsRecommend.Tables("Recommend").Rows(.GSel2.DataGrid.CurrentRowIndex)(3).tolower.trim = servobjchoice(z).ToLower.Trim Then
                                DirectCast(ctrl, ComboBox).SelectedIndex = z
                                Exit For
                            End If
                        Next
                    ElseIf dsRecommend.Tables("Recommend").Rows(.GSel2.DataGrid.CurrentRowIndex)(2).trim.tolower = "training" Then '.indexof(refertotrain.ToLower) > 0 Then 'lower(trim(.dataray(max(1,.list.listindex),3)))$lower(refertotrain)
                        'DirectCast(ctrl, ComboBox).DataSource = objchoice
                        DirectCast(ctrl, ComboBox).Items.Clear()
                        For z = 0 To objchoice.GetUpperBound(0)
                            DirectCast(ctrl, ComboBox).Items.Add(objchoice(z))
                        Next
                        For z = 0 To objchoice.GetUpperBound(0)
                            If dsRecommend.Tables("Recommend").Rows(.GSel2.DataGrid.CurrentRowIndex)(3).tolower.trim = objchoice(z).ToLower.Trim Then
                                DirectCast(ctrl, ComboBox).SelectedIndex = z
                                Exit For
                            End If
                        Next
                    ElseIf dsRecommend.Tables("Recommend").Rows(.GSel2.DataGrid.CurrentRowIndex)(2).trim.tolower = "service" Then '.indexof(refertoserv.ToLower) > 0 Then 'lower(trim(.dataray(max(1,.list.listindex),3)))$lower(refertoserv)
                        'DirectCast(ctrl, ComboBox).DataSource = servobjchoice
                        DirectCast(ctrl, ComboBox).Items.Clear()
                        For z = 0 To servobjchoice.GetUpperBound(0)
                            DirectCast(ctrl, ComboBox).Items.Add(servobjchoice(z))
                        Next
                        For z = 0 To servobjchoice.GetUpperBound(0)
                            If dsRecommend.Tables("Recommend").Rows(.GSel2.DataGrid.CurrentRowIndex)(3).tolower.trim = servobjchoice(z).ToLower.Trim Then
                                DirectCast(ctrl, ComboBox).SelectedIndex = z
                                Exit For
                            End If
                        Next
                    ElseIf dsRecommend.Tables("Recommend").Rows(.GSel2.DataGrid.CurrentRowIndex)(2).trim = "Assistive Device" Then
                        'DirectCast(ctrl, ComboBox).DataSource = assisdevchoice
                        DirectCast(ctrl, ComboBox).Items.Clear()
                        For z = 0 To assisdevchoice.GetUpperBound(0)
                            DirectCast(ctrl, ComboBox).Items.Add(assisdevchoice(z))
                        Next
                        For z = 0 To assisdevchoice.GetUpperBound(0)
                            If dsRecommend.Tables("Recommend").Rows(.GSel2.DataGrid.CurrentRowIndex)(3).tolower.trim = assisdevchoice(z).ToLower.Trim Then
                                DirectCast(ctrl, ComboBox).SelectedIndex = z
                                Exit For
                            End If
                        Next
                    ElseIf dsRecommend.Tables("Recommend").Rows(.GSel2.DataGrid.CurrentRowIndex)(2).trim = "Behavior Plan" Then
                        'DirectCast(ctrl, ComboBox).DataSource = behaviorplanchoice
                        DirectCast(ctrl, ComboBox).Items.Clear()
                        For z = 0 To aBehaviorPlan.GetUpperBound(0)
                            DirectCast(ctrl, ComboBox).Items.Add(aBehaviorPlan(z).Choice)
                        Next
                        For z = 0 To aBehaviorPlan.GetUpperBound(0)
                            If dsRecommend.Tables("Recommend").Rows(.GSel2.DataGrid.CurrentRowIndex)(3).tolower.trim = aBehaviorPlan(z).Choice.ToLower.Trim Then
                                DirectCast(ctrl, ComboBox).SelectedIndex = z
                                Exit For
                            End If
                        Next
                        'Else
                        '    DirectCast(ctrl, ComboBox).DataSource = ""
                    End If
                End If
            Next
        End With 'oGoals

    End Sub 'ActionOnDataGrid2_CurrentCellChanged
    Friend Sub ActionOn_Edit1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oGoals
            TextToCheck = .Edit1.Text
            ControlBeingChecked = .Edit1
            .btnSpellChkr.Enabled = True
        End With 'oGoals

    End Sub 'ActionOnEdit1_GotFocus

    Friend Sub ActionOn_Edit2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oGoals
            TextToCheck = .Edit2.Text
            ControlBeingChecked = .Edit2
            .btnSpellChkr.Enabled = True
        End With 'oGoals

    End Sub 'ActionOnEdit2_GotFocus

    Friend Sub ActionOn_Edit3_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oGoals
            TextToCheck = .Edit3.Text
            ControlBeingChecked = .Edit3
            .btnSpellChkr.Enabled = True
        End With 'oGoals

    End Sub 'ActionOnEdit3_GotFocus

    Friend Sub ActionDisableSpellChkr(ByVal sender As Object, ByVal e As System.EventArgs)

        oGoals.btnSpellChkr.Enabled = False

    End Sub 'ActionDisableSpellChkr

End Class
