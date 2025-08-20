Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection
Imports System.Text

Public Class cusBehaviorAssessor

    Friend AllowSteNeed As Boolean
    Friend FirstTimeThru As Boolean = True
    Friend GetsEval, UsingAnswerScores As Boolean
    'Inherits gForm.gFormMW
    Friend origHeight As Integer
    Friend origWidth As Integer
    Friend MouseIsDown = 0
    Friend AnswerScore As Integer
    Friend InsertAssessmentsDone As Boolean
    'Friend AssessorForm, fromgoalsnum, fromgoalssonum
    Private thissect2, zsct2, thissect, zsct As Integer

    'Variables for DataGrid g1 - Strengths
    Friend g1_ButtonCount As Integer
    Friend has_g1_Insert As Boolean = True
    Friend has_g1_Edit As Boolean = True
    Friend has_g1_Delete As Boolean = True
    Friend has_g1_Options As Boolean = False
    Friend has_g1_Custom As Boolean = False
    Friend da_Strengths As New OdbcDataAdapter
    Friend ds_Strengths As New DataSet
    Private Strengths_Connection As New OdbcConnection(strconn)
    Private Strengths_Cmd As OdbcCommand
    Dim Strengths_Trans As OdbcTransaction
    Friend Strengths_TransCommitted As Boolean

    'Variables for DataGrid g2 - Needs
    Friend g2_ButtonCount As Integer
    Friend has_g2_Insert As Boolean = True
    Friend has_g2_Edit As Boolean = True
    Friend has_g2_Delete As Boolean = True
    Friend has_g2_Options As Boolean = False
    Friend has_g2_Custom As Boolean = False
    Friend da_Needs As New OdbcDataAdapter
    Friend ds_Needs As New DataSet
    Private Needs_Connection As New OdbcConnection(strconn)
    Private Needs_Cmd As OdbcCommand
    Dim Needs_Trans As OdbcTransaction
    Friend Needs_TransCommitted As Boolean


    'Variables for DataGrid g3 - Recommendations
    Friend g3_ButtonCount As Integer
    Friend has_g3_Insert As Boolean = True
    Friend has_g3_Edit As Boolean = True
    Friend has_g3_Delete As Boolean = True
    Friend has_g3_Options As Boolean = True
    Friend has_g3_Custom As Boolean = False
    Friend da_Recommendations As New OdbcDataAdapter
    Friend ds_Recommendations As New DataSet
    Private Recommendations_Connection As New OdbcConnection(strconn)
    Private Recommendations_Cmd As OdbcCommand
    Dim Recommendations_Trans As OdbcTransaction
    Friend Recommendations_TransCommitted As Boolean
    Friend ratio As Double

    Private Stuff_Connection As New OdbcConnection(strconn)
    Private Stuff_Cmd As OdbcCommand
    'Friend da_Stuff As New OdbcDataAdapter
    'Friend ds_Stuff As New DataSet

    Friend Structure struSection
        Friend SectionKey As Integer
        Friend SectionNumber As Integer
        Friend StartRow As Integer
        Friend EndRow As Integer
        Friend SectionName As String
        Friend aSectionKey As Integer
        Friend Score As Integer
        Friend PossibleScore As Integer
        Friend ReservedaSectionKey As Integer
    End Structure
    Friend Structure struAssessment
        Friend Evaluate As Integer
        Friend Eval_Stren As Integer
        Friend Eval_Need As Integer
        Friend QuestKey As Integer
        Friend QuestSectKey As Integer
        Friend QuesText As String
        Friend QuestTextAnswer As String
        Friend QuestNumericAnswer As Integer
        Friend QuestControl As String
        Friend PosAnswers() As struAnswer
    End Structure
    Friend Structure struAnswer
        Friend AnswerText As String
        Friend PointValue As Integer
        Friend QuestKey As Integer
        Friend SectionKey As Integer
        Friend AnswerKey As Integer
    End Structure
    Friend Sections(0) As struSection
    Friend Assessment() As struAssessment
    'Friend Answers() As struAnswer
    Friend Structure struAssessAnswers
        Friend TextAnswer As String
        Friend NumericAnswer As Integer
    End Structure
    Friend OriginalAnswers() As struAssessAnswers
    Friend NewAnswers() As struAssessAnswers

    Friend GetsaNote As Boolean = False
    Friend Admitted As Date
    Friend Assessment_Key, Asmdone_Key, Asmdone_Key2, ServObj_Key, StrenNum, NeedNum, QuestCount, SectionCount As Integer
    Friend Strength_Prefix, Need_Prefix As String
    Friend AssessTitle As String
    Friend prompts() As Control
    Friend AnswerScores(0, 1) As String
    Friend MaxScore() As Integer
    Friend AssessQuesKtr As Integer


    Friend Sub ActionOnAssessor_Load(ByVal sender As System.Object, ByVal e As System.EventArgs)

        Dim tq As String
        Strengths_TransCommitted = True
        Needs_TransCommitted = True
        Recommendations_TransCommitted = True
        AssessorForm = PPSmain.AssessorForm

        With AssessorForm
            .Visible = False
            origHeight = .Height
            origWidth = .Width
            .origHeight = .ClientSize.Height
            .origWidth = .ClientSize.Width
            .Height = PPSMainForm.ClientRectangle.Height - SystemInformation.MenuHeight
            .Width = PPSMainForm.ClientRectangle.Width
            .Top = heightTitleBar + SystemInformation.MenuHeight + borderSize
            .Left = 0
            InsertAssessmentsDone = True

            FromGoals = False
            FromAssess = True
            Try
                Stuff_Connection.Open()
                Stuff_Cmd = Stuff_Connection.CreateCommand
            Catch ex As Exception
                MsgBox("Error:  Unable to open connection! " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
            End Try

            If FromToDo Then
                MsgBox("need to finish query", MsgBoxStyle.OkOnly)
                'tq="select admitted from clients where client_key="+ppsmain.ToDoForm.  ltrim(str(todoform.pageframe1.page1.gsel1.dataray[todoform.pageframe1.page1.gsel1.list.listindex,13]))
            Else
                tq = "select admitted from clients where client_key=" + openclikey.ToString.Trim
            End If
            Dim da_Stuff As New OdbcDataAdapter
            Dim ds_Stuff As New DataSet
            Try
                Stuff_Cmd.CommandText = tq
                da_Stuff.SelectCommand = Stuff_Cmd
                da_Stuff.Fill(ds_Stuff, "clients")
                If ds_Stuff.Tables(0).Rows.Count > 0 Then
                    .Admitted = ds_Stuff.Tables(0).Rows(0)(0)
                End If
            Catch ex As Exception

            End Try


            'If fromtodo Then
            '    ParentForm = ToDoForm
            'Else
            '    ParentForm = mpfform
            'End If
            'parentform.alwaysontop=false
            '.alwaysontop=true

            '        ParentForm = ""
            '        release(ParentForm)
            '* load assessment

            Load_Strengths_Data()
            .DataGrid1.DataSource = ds_Strengths
            .DataGrid1.DataMember = "Strengths"

            Dim ts1 As New DataGridTableStyle
            ts1.MappingName = "Strengths"
            Dim myDataCol1 As New DataGridTextBoxColumn

            '0. rtrim(staff.ffirst)+' '+staff.llast as staffull, 
            '1. assessments.title, 
            '2. assessment_section_done.sectioname, 
            '3. strengths.ddate, 

            With ts1.GridColumnStyles
                ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(0)
                    .HeaderText = "Submitted By"
                    .MappingName = "staffull"
                    .Width = 0.25 * AssessorForm.DataGrid1.Width '50 '.DataGrid1.Width
                    .NullText = String.Empty
                End With
                ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(1)
                    .HeaderText = "Assessment (if any)"
                    .MappingName = "title"
                    .Width = 0.25 * AssessorForm.DataGrid1.Width  '50 '.DataGrid1.Width
                    .NullText = String.Empty
                End With
                ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(2)
                    .HeaderText = "Section"
                    .MappingName = "sectioname"
                    .Width = 0.25 * AssessorForm.DataGrid1.Width  '50 '.DataGrid1.Width
                    .NullText = String.Empty
                End With
                Dim myDataCol11 As New DataGridDatePickerColumn
                ts1.GridColumnStyles.Add(myDataCol11)
                With .Item(3)
                    .HeaderText = "Date"
                    .MappingName = "ddate"
                    .Width = 0.25 * AssessorForm.DataGrid1.Width  '50 '.DataGrid1.Width
                    .NullText = String.Empty
                End With

                'Repeat the following block for each column to be displayed in the datagrid

                'ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
                'With .Item(1)                              'Remember to change the Item number!!
                '    .HeaderText = "Objective Title"
                '    .MappingName = "title"
                '    .Width = 0.4 * .DataGrid1.Width  '50 '.DataGrid1.Width
                '    .NullText = String.Empty
                'End With

                ts1.GridColumnStyles.Add(myDataCol1)
                AssessorForm.DataGrid1.TableStyles.Add(ts1)
            End With
            .DataGrid1.CaptionVisible = False
            SetUpDatagrid1Buttons()
            Strengths_Enabler(False)
            'Add Databindings here
            '0. rtrim(staff.ffirst)+' '+staff.llast as staffull, 
            '1. assessments.title, 
            '2. assessment_section_done.sectioname, 
            '3. strengths.ddate, 
            '4. strengths.strength, 
            '5. strengths.staff_key, 
            '6. strengths.asection_key, 
            '7. strengths.strength_key 

            Load_Needs_Data()
            .DataGrid2.DataSource = ds_Needs
            .DataGrid2.DataMember = "Needs"

            Dim ts2 As New DataGridTableStyle
            ts2.MappingName = "Needs"
            Dim myDataCol2 As New DataGridTextBoxColumn

            '0. rtrim(staff.ffirst)+' '+staff.llast as staffull, 
            '1. assessments.title, 
            '2. assessment_section_done.sectioname, 
            '3. needs.ddate, 

            With ts2.GridColumnStyles
                ts2.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(0)
                    .HeaderText = "Submitted By"
                    .MappingName = "staffull"
                    .Width = 0.25 * AssessorForm.DataGrid1.Width '50 '.DataGrid1.Width
                    .NullText = String.Empty
                End With
                ts2.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(1)
                    .HeaderText = "Assessment (if any)"
                    .MappingName = "title"
                    .Width = 0.25 * AssessorForm.DataGrid1.Width  '50 '.DataGrid1.Width
                    .NullText = String.Empty
                End With
                ts2.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(2)
                    .HeaderText = "Section"
                    .MappingName = "sectioname"
                    .Width = 0.25 * AssessorForm.DataGrid1.Width  '50 '.DataGrid1.Width
                    .NullText = String.Empty
                End With
                Dim myDataCol21 As New DataGridDatePickerColumn
                ts2.GridColumnStyles.Add(myDataCol21)
                With .Item(3)
                    .HeaderText = "Date"
                    .MappingName = "ddate"
                    .Width = 0.25 * AssessorForm.DataGrid1.Width  '50 '.DataGrid1.Width
                    .NullText = String.Empty
                End With


                ts2.GridColumnStyles.Add(myDataCol2)
                AssessorForm.DataGrid2.TableStyles.Add(ts2)
            End With
            .DataGrid2.CaptionVisible = False
            SetUpDatagrid2Buttons()
            Needs_Enabler(False)
            'Add Databindings here
            '0. rtrim(staff.ffirst)+' '+staff.llast as staffull, 
            '1. assessments.title, 
            '2. assessment_section_done.sectioname, 
            '3. needs.ddate, 
            '4. needs.need, 
            '5. needs.staff_key, 
            '6. needs.asection_key, 
            '7. needs.need_key 

            Load_Recommendations_Data()
            .DataGrid3.DataSource = ds_Recommendations
            .DataGrid3.DataMember = "Recommendations"
            .g3_Options.Text = "Go To"
            Dim ts3 As New DataGridTableStyle
            ts3.MappingName = "Recommendations"
            Dim myDataCol3 As New DataGridTextBoxColumn

            ' 0. recommendations.title, 
            ' 1. recommendations.status, 
            ' 2. rtype, 
            '      case when tobj_key>0 then rtrim(objectiv.objno)+' '+objectiv.progtitle when sobj_key>0 then rtrim(servobj.objno)+' '+servobj.title when recommendations.assisdev_key>0 then assisdev.devicetype when recommendations.bhvpln_key>0 then rtrim(bhvplans.objno)+' '+bhvplans.title else ' ' end 
            ' 3. as number, 

            With ts3.GridColumnStyles
                ts3.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(0)
                    .HeaderText = "Title"
                    .MappingName = "title"
                    .Width = 0.25 * AssessorForm.DataGrid2.Width '50 '.DataGrid3.Width
                    .NullText = String.Empty
                End With
                ts3.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(1)
                    .HeaderText = "Status"
                    .MappingName = "status"
                    .Width = 0.23 * AssessorForm.DataGrid2.Width  '50 '.DataGrid3.Width
                    .NullText = String.Empty
                End With
                ts3.GridColumnStyles.Add(New DataGridTextBoxColumn)
                MsgBox("remember to set up datagrid combobox", MsgBoxStyle.OkOnly)
                'if lower(trim(.dataray[max(1,.list.listindex),3]))$lower(refertotrain)
                '              .textbox4.rowsource = "objchoice"
                'elseif lower(trim(.dataray[max(1,.list.listindex),3]))$lower(refertoserv)
                '              .textbox4.rowsource = "servobjchoice"
                'elseif trim(.dataray[max(1,.list.listindex),3])="Assistive Device"
                '              .textbox4.rowsource = "assisdevchoice"
                '          Else
                '              .textbox4.rowsource = ""
                '          End If
                '          .textbox4.refresh()
                With .Item(2)
                    .HeaderText = "Type"
                    .MappingName = "rtype"
                    .Width = 0.23 * AssessorForm.DataGrid2.Width  '50 '.DataGrid3.Width
                    .NullText = String.Empty
                End With
                ts3.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(3)
                    .HeaderText = "Number"
                    .MappingName = "number"
                    .Width = 0.23 * AssessorForm.DataGrid2.Width  '50 '.DataGrid3.Width
                    .NullText = String.Empty
                End With

                'Repeat the following block for each column to be displayed in the datagrid

                'ts3.GridColumnStyles.Add(New DataGridTextBoxColumn)
                'With .Item(1)                              'Remember to change the Item number!!
                '    .HeaderText = "Objective Title"
                '    .MappingName = "title"
                '    .Width = 0.4 * .DataGrid3.Width  '50 '.DataGrid3.Width
                '    .NullText = String.Empty
                'End With

                ts3.GridColumnStyles.Add(myDataCol3)
                AssessorForm.DataGrid3.TableStyles.Add(ts3)
            End With
            .DataGrid3.CaptionVisible = False
            SetUpDatagrid3Buttons()
            Recommendations_Enabler(False)
            'Add Databindings here
            ' 0. recommendations.title, 
            ' 1. recommendations.status, 
            ' 2. rtype, 
            '      case when tobj_key>0 then rtrim(objectiv.objno)+' '+objectiv.progtitle when sobj_key>0 then rtrim(servobj.objno)+' '+servobj.title when recommendations.assisdev_key>0 then assisdev.devicetype when recommendations.bhvpln_key>0 then rtrim(bhvplans.objno)+' '+bhvplans.title else ' ' end 
            ' 3. as number, 
            ' 4. rtrim(staff.ffirst)+' '+staff.llast as staffull, 
            ' 5. recommendations.discipline, 
            ' 6. recommendations.asection_key, 
            ' 7. assessments.title, 
            ' 8. assessment_section_done.sectioname, 
            ' 9. Recommendations.staff_key, 
            '10. Recommendations.tobj_key, 
            '11. Recommendations.sobj_key, 
            '12. Recommendations.assisdev_key, 
            '13. Recommendations.goal_key, 
            '14. recommendations.accepted, 
            '15. recommendations.declined, 
            '16. recommendations.recommendation, 
            '17. recommendations.rationale, 
            '18. recommendations.bhvpln_key, 
            '19. recommendations.recomend_key 


            GetQuestionsAndAnswers()
            If Asmdone_Key = 0 Then
                Asmdone_Key2 = GetaKey("ASSESSMENTS_DONE")
                If FromToDo Then
                    'todoform.pageframe1.page1.gsel1.dataray[max(1,todoform.pageframe1.page1.gsel1.list.listindex),20]=.asmdone_key2
                    ToDoForm.dsToDoList.Tables(0).Rows(ToDoForm.DataGrid1.CurrentRowIndex)(19) = Asmdone_Key2
                Else
                    mpfform.dsplans.Tables(0).rows(mpfform.DataGrid1.CurrentRowIndex)(14) = Asmdone_Key2 '.gsel2.dataray[max(1,mpfform.gsel2.list.listindex),15]=.asmdone_key2
                End If
            Else
                Asmdone_Key2 = Asmdone_Key
            End If

        End With 'AssessorForm
        SetupTabPage1()
        ResizeMe2(Me)

    End Sub 'ActionOnAssessor_Load

    Private Sub Load_Strengths_Data()
        Dim tq As String

        If Strengths_TransCommitted Then
            Get_Strengths_Connection()
            Strengths_Trans = Strengths_Connection.BeginTransaction(IsolationLevel.ReadUncommitted)
            Strengths_Cmd.Transaction = Strengths_Trans
            Strengths_TransCommitted = False
        End If

        '0. rtrim(staff.ffirst)+' '+staff.llast as staffull, 
        '1. assessments.title, 
        '2. assessment_section_done.sectioname, 
        '3. strengths.ddate, 
        '4. strengths.strength, 
        '5. strengths.staff_key, 
        '6. strengths.asection_key, 
        '7. strengths.strength_key 

        tq = "select rtrim(staff.ffirst)+' '+staff.llast as staffull, assessments.title, assessment_section_done.sectioname, strengths.ddate, strengths.strength, strengths.staff_key, strengths.asection_key, strengths.strength_key from strengths join "
        tq = tq + "assessment_section_done on strengths.asection_key=assessment_section_done.asection_key join assessments_done on assessments_done.asmdone_key=assessment_section_done"
        tq = tq + ".asmdone_key join assessments on assessments_done.assessment_key=assessments.assessment_key join assess_section on assessment_section_done.section_key=assess_section"
        tq = tq + ".section_key join staff on strengths.staff_key=staff.staff_key where assessments_done.asmdone_key="
        tq = tq + mAsmdone_key.ToString.Trim
        'If ParentForm.heldstrengthcount > 0 Then
        '    declare me.pageframe1.page2.gsel1.dataray[alen(parentform.heldstrengths,1),alen(parentform.heldstrengths,2)]
        '    acopy(ParentForm.heldstrengths, Me.pageframe1.page2.gsel1.dataray)
        '    Me.pageframe1.page2.gsel1.rowcount = ParentForm.heldstrengthcount
        '    Me.pageframe1.page2.gsel1.list.requery()
        'Else
        '    .dataload()
        'End If

        Try
            Strengths_Cmd.CommandText = tq
            da_Strengths.SelectCommand = Strengths_Cmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(da_Strengths)
            da_Strengths.Fill(ds_Strengths, "Strengths")
            Try
                da_Strengths.InsertCommand = cb.GetInsertCommand()
            Catch ex As Exception
                tq = "Insert Strengths (ddate, strength, staff_key, asection_key, strength_key) values (?,?,?,?,?)"
                da_Strengths.InsertCommand = New OdbcCommand(tq, Strengths_Connection)
                '3. STRENGTHS.DDATE, 
                da_Strengths.InsertCommand.Parameters.Add("@DDATE", OdbcType.DateTime)
                da_Strengths.InsertCommand.Parameters(0).SourceColumn = "DDATE"
                '4. STRENGTHS.STRENGTH, 
                da_Strengths.InsertCommand.Parameters.Add("@STRENGTH", OdbcType.Char)
                da_Strengths.InsertCommand.Parameters(1).SourceColumn = "STRENGTH"
                '5. STRENGTHS.STAFF_KEY, 
                da_Strengths.InsertCommand.Parameters.Add("@STAFF_KEY", OdbcType.Int)
                da_Strengths.InsertCommand.Parameters(2).SourceColumn = "STAFF_KEY"
                '6. STRENGTHS.ASECTION_KEY, 
                da_Strengths.InsertCommand.Parameters.Add("@ASECTION_KEY", OdbcType.Int)
                da_Strengths.InsertCommand.Parameters(3).SourceColumn = "ASECTION_KEY"
                '7. STRENGTHS.STRENGTH_KEY 
                da_Strengths.InsertCommand.Parameters.Add("@STRENGTH_KEY", OdbcType.Int)
                da_Strengths.InsertCommand.Parameters(4).SourceColumn = "STRENGTH_KEY"
                da_Strengths.InsertCommand.Transaction = da_Strengths.SelectCommand.Transaction
            End Try
            Try
                da_Strengths.UpdateCommand = cb.GetUpdateCommand()
            Catch ex As Exception
                tq = "UPDATE STRENGTHS SET ddate=?,strength=?,staff_key=?,asection_key=? WHERE strength_key=?"
                da_Strengths.UpdateCommand = New OdbcCommand(tq, Strengths_Connection)
                '3. STRENGTHS.DDATE, 
                da_Strengths.UpdateCommand.Parameters.Add("@DDATE", OdbcType.DateTime)
                da_Strengths.UpdateCommand.Parameters(0).SourceColumn = "DDATE"
                '4. STRENGTHS.STRENGTH, 
                da_Strengths.UpdateCommand.Parameters.Add("@STRENGTH", OdbcType.Char)
                da_Strengths.UpdateCommand.Parameters(1).SourceColumn = "STRENGTH"
                '5. STRENGTHS.STAFF_KEY, 
                da_Strengths.UpdateCommand.Parameters.Add("@STAFF_KEY", OdbcType.Int)
                da_Strengths.UpdateCommand.Parameters(2).SourceColumn = "STAFF_KEY"
                '6. STRENGTHS.ASECTION_KEY, 
                da_Strengths.UpdateCommand.Parameters.Add("@ASECTION_KEY", OdbcType.Int)
                da_Strengths.UpdateCommand.Parameters(3).SourceColumn = "ASECTION_KEY"
                '7. STRENGTHS.STRENGTH_KEY 
                da_Strengths.UpdateCommand.Parameters.Add("@STRENGTH_KEY", OdbcType.Int)
                da_Strengths.UpdateCommand.Parameters(4).SourceColumn = "STRENGTH_KEY"
                da_Strengths.UpdateCommand.Transaction = da_Strengths.InsertCommand.Transaction
            End Try
            Try
                da_Strengths.DeleteCommand = cb.GetDeleteCommand()
            Catch ex As Exception
                da_Strengths.DeleteCommand = New OdbcCommand("DELETE Strengths WHERE Strengths_KEY = ?", Strengths_Connection)
                da_Strengths.DeleteCommand.Parameters.Add("@STRENGTH_KEY", OdbcType.Int)
                da_Strengths.DeleteCommand.Parameters(0).Value = "STRENGTH_KEY"
                da_Strengths.DeleteCommand.Transaction = da_Strengths.InsertCommand.Transaction
            End Try
        Catch ex As Exception
            MsgBox("Error: Unable to access Strengths - " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Strengths")
        End Try
    End Sub
    Private Function Get_Strengths_Connection() As OdbcConnection
        Try
            Strengths_Connection.Open()
            Strengths_Cmd = Strengths_Connection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection for Strengths table" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return Strengths_Connection
    End Function
    Private Sub Load_Needs_Data()
        Dim tq As String

        If Needs_TransCommitted Then
            Get_Needs_Connection()
            Needs_Trans = Needs_Connection.BeginTransaction(IsolationLevel.ReadUncommitted)
            Needs_Cmd.Transaction = Needs_Trans
            Needs_TransCommitted = False
        End If

        '0. rtrim(staff.ffirst)+' '+staff.llast as staffull, 
        '1. assessments.title, 
        '2. assessment_section_done.sectioname, 
        '3. needs.ddate, 
        '4. needs.need, 
        '5. needs.staff_key, 
        '6. needs.asection_key, 
        '7. needs.need_key 


        tq = "select rtrim(staff.ffirst)+' '+staff.llast as staffull, assessments.title, assessment_section_done.sectioname, needs.ddate, needs.need, needs.staff_key, needs.asection_key, needs.need_key from needs join assessment_section_done on needs.asection_key="
        tq = tq + "assessment_section_done.asection_key join assessments_done on assessments_done.asmdone_key=assessment_section_done.asmdone_key join assessments on assessments_done."
        tq = tq + "assessment_key=assessments.assessment_key join assess_section on assessment_section_done.section_key=assess_section.section_key join staff on needs.staff_key="
        tq = tq + "staff.staff_key where assessments_done.asmdone_key=" + LTrim(Str(mAsmdone_key))
        'If ParentForm.heldneedcount > 0 Then
        '    declare me.pageframe1.page3.gsel1.dataray[alen(parentform.heldneeds,1),alen(parentform.heldneeds,2)]
        '    acopy(ParentForm.heldneeds, Me.pageframe1.page3.gsel1.dataray)
        '    Me.pageframe1.page3.gsel1.rowcount = ParentForm.heldneedcount
        '    Me.pageframe1.page3.gsel1.list.requery()
        'Else
        '    .dataload()
        'End If

        Try
            Needs_Cmd.CommandText = tq
            da_Needs.SelectCommand = Needs_Cmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(da_Needs)
            da_Needs.Fill(ds_Needs, "Needs")
            Try
                da_Needs.InsertCommand = cb.GetInsertCommand()
            Catch ex As Exception
                tq = "Insert Needs (ddate, need, staff_key, asection_key, need_key) values (?,?,?,?,?)"
                da_Needs.InsertCommand = New OdbcCommand(tq, Needs_Connection)
                '3. Needs.DDATE, 
                da_Needs.InsertCommand.Parameters.Add("@DDATE", OdbcType.DateTime)
                da_Needs.InsertCommand.Parameters(0).SourceColumn = "DDATE"
                '4. Needs.STRENGTH, 
                da_Needs.InsertCommand.Parameters.Add("@STRENGTH", OdbcType.Char)
                da_Needs.InsertCommand.Parameters(1).SourceColumn = "STRENGTH"
                '5. Needs.STAFF_KEY, 
                da_Needs.InsertCommand.Parameters.Add("@STAFF_KEY", OdbcType.Int)
                da_Needs.InsertCommand.Parameters(2).SourceColumn = "STAFF_KEY"
                '6. Needs.ASECTION_KEY, 
                da_Needs.InsertCommand.Parameters.Add("@ASECTION_KEY", OdbcType.Int)
                da_Needs.InsertCommand.Parameters(3).SourceColumn = "ASECTION_KEY"
                '7. Needs.NEED_KEY 
                da_Needs.InsertCommand.Parameters.Add("@NEED_KEY", OdbcType.Int)
                da_Needs.InsertCommand.Parameters(4).SourceColumn = "NEED_KEY"
                da_Needs.InsertCommand.Transaction = da_Needs.SelectCommand.Transaction
            End Try
            Try
                da_Needs.UpdateCommand = cb.GetUpdateCommand()
            Catch ex As Exception
                tq = "UPDATE Needs SET ddate=?,strength=?,staff_key=?,asection_key=? WHERE strength_key=?"
                da_Needs.UpdateCommand = New OdbcCommand(tq, Needs_Connection)
                '3. Needs.DDATE, 
                da_Needs.UpdateCommand.Parameters.Add("@DDATE", OdbcType.DateTime)
                da_Needs.UpdateCommand.Parameters(0).SourceColumn = "DDATE"
                '4. Needs.STRENGTH, 
                da_Needs.UpdateCommand.Parameters.Add("@STRENGTH", OdbcType.Char)
                da_Needs.UpdateCommand.Parameters(1).SourceColumn = "STRENGTH"
                '5. Needs.STAFF_KEY, 
                da_Needs.UpdateCommand.Parameters.Add("@STAFF_KEY", OdbcType.Int)
                da_Needs.UpdateCommand.Parameters(2).SourceColumn = "STAFF_KEY"
                '6. Needs.ASECTION_KEY, 
                da_Needs.UpdateCommand.Parameters.Add("@ASECTION_KEY", OdbcType.Int)
                da_Needs.UpdateCommand.Parameters(3).SourceColumn = "ASECTION_KEY"
                '7. Needs.NEED_KEY 
                da_Needs.UpdateCommand.Parameters.Add("@NEED_KEY", OdbcType.Int)
                da_Needs.UpdateCommand.Parameters(4).SourceColumn = "NEED_KEY"
                da_Needs.UpdateCommand.Transaction = da_Needs.InsertCommand.Transaction
            End Try
            Try
                da_Needs.DeleteCommand = cb.GetDeleteCommand()
            Catch ex As Exception
                da_Needs.DeleteCommand = New OdbcCommand("DELETE Needs WHERE NEED_KEY = ?", Needs_Connection)
                da_Needs.DeleteCommand.Parameters.Add("@NEED_KEY", OdbcType.Int)
                da_Needs.DeleteCommand.Parameters(0).Value = "NEED_KEY"
                da_Needs.DeleteCommand.Transaction = da_Needs.InsertCommand.Transaction
            End Try
        Catch ex As Exception
            MsgBox("Error: Unable to access Needs - " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Needs")
        End Try
    End Sub
    Private Function Get_Needs_Connection() As OdbcConnection
        Try
            Needs_Connection.Open()
            Needs_Cmd = Needs_Connection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection for Needs table" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return Needs_Connection
    End Function
    Private Sub Load_Recommendations_Data()
        Dim tq As String

        If Recommendations_TransCommitted Then
            Get_Recommendations_Connection()
            Recommendations_Trans = Recommendations_Connection.BeginTransaction(IsolationLevel.ReadUncommitted)
            Recommendations_Cmd.Transaction = Recommendations_Trans
            Recommendations_TransCommitted = False
        End If

        ' 0. recommendations.title, 
        ' 1. recommendations.status, 
        ' 2. rtype, 
        '      case when tobj_key>0 then rtrim(objectiv.objno)+' '+objectiv.progtitle when sobj_key>0 then rtrim(servobj.objno)+' '+servobj.title when recommendations.assisdev_key>0 then assisdev.devicetype when recommendations.bhvpln_key>0 then rtrim(bhvplans.objno)+' '+bhvplans.title else ' ' end 
        ' 3. as number, 
        ' 4. rtrim(staff.ffirst)+' '+staff.llast as staffull, 
        ' 5. recommendations.discipline, 
        ' 6. recommendations.asection_key, 
        ' 7. assessments.title, 
        ' 8. assessment_section_done.sectioname, 
        ' 9. Recommendations.staff_key, 
        '10. Recommendations.tobj_key, 
        '11. Recommendations.sobj_key, 
        '12. Recommendations.assisdev_key, 
        '13. Recommendations.goal_key, 
        '14. recommendations.accepted, 
        '15. recommendations.declined, 
        '16. recommendations.recommendation, 
        '17. recommendations.rationale, 
        '18. recommendations.bhvpln_key, 
        '19. recommendations.recomend_key 

        If multibhvplans Then
            tq = "select recommendations.title, recommendations.status, rtype, case when tobj_key>0 then rtrim(objectiv.objno)+' '+objectiv.progtitle when sobj_key>0 then rtrim(servobj.objno)+' '+servobj.title when recommendations.assisdev_key>0 then assisdev."
            tq = tq + "devicetype when recommendations.bhvpln_key>0 then rtrim(bhvplans.objno)+' '+bhvplans.title else ' ' end as number, rtrim(staff.ffirst)+' '+staff.llast as staffull, recommendations.discipline, recommendations."
            tq = tq + "asection_key, assessments.title, assessment_section_done.sectioname, recommendations.staff_key, recommendations.tobj_key, recommendations.sobj_key, recommendations.assisdev_key, recommendations.goal_key, "
            tq = tq + "recommendations.accepted, recommendations.declined, recommendations.recommendation, recommendations.rationale, recommendations.bhvpln_key, recommendations.recomend_key from recommendations join assessment_section_done on recommendations"
            tq = tq + ".asection_key=assessment_section_done.asection_key join assessments_done on assessments_done.asmdone_key=assessment_section_done.asmdone_key join assessments on assessments_done."
            tq = tq + "assessment_key=assessments.assessment_key left outer join staff on recommendations.staff_key=staff.staff_key left outer join objectiv on recommendations.tobj_key=objectiv.obj_key left outer join servobj on recommendations"
            tq = tq + ".sobj_key=servobj.servobj_key left outer join bhvplans on recommendations.bhvpln_key=bhvplans.bhvpln_key left outer join assisdev on recommendations.assisdev_key=assisdev.assisdev_key join clients on recommendations.client_key="
            tq = tq + "clients.client_key where assessments_done.asmdone_key=" + LTrim(Str(mAsmdone_key))
        Else
            tq = "select recommendations.title, recommendations.status, rtype, case when tobj_key>0 then rtrim(objectiv.objno)+' '+objectiv.progtitle when sobj_key>0 then rtrim(servobj.objno)+' '+servobj.title when recommendations.assisdev_key>0 then assisdev."
            tq = tq + "devicetype when recommendations.status='Behavior Plan' then rtrim(clients.behavobjno)+' '+clients.behavtitle else ' ' end as number, rtrim(staff.ffirst)+' '+staff.llast as staffull, recommendations.discipline, recommendations."
            tq = tq + "asection_key, assessments.title, assessment_section_done.sectioname, recommendations.staff_key, recommendations.tobj_key, recommendations.sobj_key, recommendations.assisdev_key, recommendations.goal_key, "
            tq = tq + "recommendations.accepted, recommendations.declined, recommendations.recommendation, recommendations.rationale, recommendations.bhvpln_key, recommendations.recomend_key from recommendations join assessment_section_done on recommendations"
            tq = tq + ".asection_key=assessment_section_done.asection_key join assessments_done on assessments_done.asmdone_key=assessment_section_done.asmdone_key join assessments on assessments_done."
            tq = tq + "assessment_key=assessments.assessment_key left outer join staff on recommendations.staff_key=staff.staff_key left outer join objectiv on recommendations.tobj_key=objectiv.obj_key left outer join servobj on recommendations"
            tq = tq + ".sobj_key=servobj.servobj_key left outer join assisdev on recommendations.assisdev_key=assisdev.assisdev_key join clients on recommendations.client_key=clients.client_key where assessments_done.asmdone_key=" + LTrim(Str(mAsmdone_key))
        End If
        'If ParentForm.heldrecommendationcount > 0 Then
        '    declare me.pageframe1.page4.gsel1.dataray[alen(parentform.heldrecommendations,1),alen(parentform.heldrecommendations,2)]
        '    acopy(ParentForm.heldrecommendations, Me.pageframe1.page4.gsel1.dataray)
        '    Me.pageframe1.page4.gsel1.rowcount = ParentForm.heldrecommendationcount
        '    Me.pageframe1.page4.gsel1.list.requery()
        'Else
        '    .dataload()
        '    For z = 1 To .rowcount
        '         if isnull(.dataray[z,4])
        '              .dataray[z,4]="None"
        '        End If
        '    Next
        'End If

        Try
            Recommendations_Cmd.CommandText = tq
            da_Recommendations.SelectCommand = Recommendations_Cmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(da_Recommendations)
            da_Recommendations.Fill(ds_Recommendations, "Recommendations")
            Try
                da_Recommendations.InsertCommand = cb.GetInsertCommand()
            Catch ex As Exception
                tq = "insert recommendations (TITLE, STATUS, RTYPE, DISCIPLINE, ASECTION_KEY, STAFF_KEY, TOBJ_KEY, SOBJ_KEY, ASSISDEV_KEY, GOAL_KEY, ACCEPTED, DECLINED, RECOMMENDATION, RATIONALE, BHVPLN_KEY, RECOMEND_KEY) values (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)"
                da_Recommendations.InsertCommand = New OdbcCommand(tq, Recommendations_Connection)
                ' 0. TITLE, 
                da_Recommendations.InsertCommand.Parameters.Add("@TITLE", OdbcType.Char)
                da_Recommendations.InsertCommand.Parameters(0).SourceColumn = "TITLE"
                ' 1. STATUS, 
                da_Recommendations.InsertCommand.Parameters.Add("@STATUS", OdbcType.Char)
                da_Recommendations.InsertCommand.Parameters(1).SourceColumn = "STATUS"
                ' 2. RTYPE, 
                da_Recommendations.InsertCommand.Parameters.Add("@RTYPE", OdbcType.Char)
                da_Recommendations.InsertCommand.Parameters(2).SourceColumn = "RTYPE"
                ' 5. DISCIPLINE, 
                da_Recommendations.InsertCommand.Parameters.Add("@TITLE", OdbcType.Char)
                da_Recommendations.InsertCommand.Parameters(3).SourceColumn = "TITLE"
                ' 6. ASECTION_KEY, 
                da_Recommendations.InsertCommand.Parameters.Add("@DISCIPLINE", OdbcType.Int)
                da_Recommendations.InsertCommand.Parameters(4).SourceColumn = "DISCIPLINE"
                ' 9. STAFF_KEY, 
                da_Recommendations.InsertCommand.Parameters.Add("@STAFF_KEY", OdbcType.Int)
                da_Recommendations.InsertCommand.Parameters(5).SourceColumn = "STAFF_KEY"
                '10. TOBJ_KEY, 
                da_Recommendations.InsertCommand.Parameters.Add("@TOBJ_KEY", OdbcType.Int)
                da_Recommendations.InsertCommand.Parameters(6).SourceColumn = "TOBJ_KEY"
                '11. SOBJ_KEY, 
                da_Recommendations.InsertCommand.Parameters.Add("@SOBJ_KEY", OdbcType.Int)
                da_Recommendations.InsertCommand.Parameters(7).SourceColumn = "SOBJ_KEY"
                '12. ASSISDEV_KEY, 
                da_Recommendations.InsertCommand.Parameters.Add("@ASSISDEV_KEY", OdbcType.Int)
                da_Recommendations.InsertCommand.Parameters(8).SourceColumn = "ASSISDEV_KEY"
                '13. GOAL_KEY, 
                da_Recommendations.InsertCommand.Parameters.Add("@GOAL_KEY", OdbcType.Int)
                da_Recommendations.InsertCommand.Parameters(9).SourceColumn = "GOAL_KEY"
                '14. ACCEPTED, 
                da_Recommendations.InsertCommand.Parameters.Add("@ACCEPTED", OdbcType.Bit)
                da_Recommendations.InsertCommand.Parameters(10).SourceColumn = "ACCEPTED"
                '15. DECLINED, 
                da_Recommendations.InsertCommand.Parameters.Add("@DECLINED", OdbcType.Bit)
                da_Recommendations.InsertCommand.Parameters(11).SourceColumn = "DECLINED"
                '16. RECOMMENDATION, 
                da_Recommendations.InsertCommand.Parameters.Add("@RECOMMENDATION", OdbcType.Char)
                da_Recommendations.InsertCommand.Parameters(12).SourceColumn = "RECOMMENDATION"
                '17. RATIONALE, 
                da_Recommendations.InsertCommand.Parameters.Add("@RATIONALE", OdbcType.Char)
                da_Recommendations.InsertCommand.Parameters(13).SourceColumn = "RATIONALE"
                '18. BHVPLN_KEY, 
                da_Recommendations.InsertCommand.Parameters.Add("@BHVPLN_KEY", OdbcType.Int)
                da_Recommendations.InsertCommand.Parameters(14).SourceColumn = "BHVPLN_KEY"
                '19. RECOMEND_KEY 
                da_Recommendations.InsertCommand.Parameters.Add("@RECOMEND_KEY", OdbcType.Int)
                da_Recommendations.InsertCommand.Parameters(15).SourceColumn = "RECOMEND_KEY"
                da_Recommendations.InsertCommand.Transaction = da_Recommendations.SelectCommand.Transaction
            End Try
            Try
                da_Recommendations.UpdateCommand = cb.GetUpdateCommand()
            Catch ex As Exception
                tq = "update recommendations set TITLE=?, STATUS=?, RTYPE=?, DISCIPLINE=?, ASECTION_KEY=?, STAFF_KEY=?, TOBJ_KEY=?, SOBJ_KEY=?, ASSISDEV_KEY=?, GOAL_KEY=?, ACCEPTED=?, DECLINED=?, RECOMMENDATION=?, RATIONALE=?, BHVPLN_KEY=? where RECOMEND_KEY=?"
                da_Recommendations.UpdateCommand = New OdbcCommand(tq, Recommendations_Connection)
                ' 0. TITLE, 
                da_Recommendations.UpdateCommand.Parameters.Add("@TITLE", OdbcType.Char)
                da_Recommendations.UpdateCommand.Parameters(0).SourceColumn = "TITLE"
                ' 1. STATUS, 
                da_Recommendations.UpdateCommand.Parameters.Add("@STATUS", OdbcType.Char)
                da_Recommendations.UpdateCommand.Parameters(1).SourceColumn = "STATUS"
                ' 2. RTYPE, 
                da_Recommendations.UpdateCommand.Parameters.Add("@RTYPE", OdbcType.Char)
                da_Recommendations.UpdateCommand.Parameters(2).SourceColumn = "RTYPE"
                ' 5. DISCIPLINE, 
                da_Recommendations.UpdateCommand.Parameters.Add("@TITLE", OdbcType.Char)
                da_Recommendations.UpdateCommand.Parameters(3).SourceColumn = "TITLE"
                ' 6. ASECTION_KEY, 
                da_Recommendations.UpdateCommand.Parameters.Add("@DISCIPLINE", OdbcType.Int)
                da_Recommendations.UpdateCommand.Parameters(4).SourceColumn = "DISCIPLINE"
                ' 9. STAFF_KEY, 
                da_Recommendations.UpdateCommand.Parameters.Add("@STAFF_KEY", OdbcType.Int)
                da_Recommendations.UpdateCommand.Parameters(5).SourceColumn = "STAFF_KEY"
                '10. TOBJ_KEY, 
                da_Recommendations.UpdateCommand.Parameters.Add("@TOBJ_KEY", OdbcType.Int)
                da_Recommendations.UpdateCommand.Parameters(6).SourceColumn = "TOBJ_KEY"
                '11. SOBJ_KEY, 
                da_Recommendations.UpdateCommand.Parameters.Add("@SOBJ_KEY", OdbcType.Int)
                da_Recommendations.UpdateCommand.Parameters(7).SourceColumn = "SOBJ_KEY"
                '12. ASSISDEV_KEY, 
                da_Recommendations.UpdateCommand.Parameters.Add("@ASSISDEV_KEY", OdbcType.Int)
                da_Recommendations.UpdateCommand.Parameters(8).SourceColumn = "ASSISDEV_KEY"
                '13. GOAL_KEY, 
                da_Recommendations.UpdateCommand.Parameters.Add("@GOAL_KEY", OdbcType.Int)
                da_Recommendations.UpdateCommand.Parameters(9).SourceColumn = "GOAL_KEY"
                '14. ACCEPTED, 
                da_Recommendations.UpdateCommand.Parameters.Add("@ACCEPTED", OdbcType.Bit)
                da_Recommendations.UpdateCommand.Parameters(10).SourceColumn = "ACCEPTED"
                '15. DECLINED, 
                da_Recommendations.UpdateCommand.Parameters.Add("@DECLINED", OdbcType.Bit)
                da_Recommendations.UpdateCommand.Parameters(11).SourceColumn = "DECLINED"
                '16. RECOMMENDATION, 
                da_Recommendations.UpdateCommand.Parameters.Add("@RECOMMENDATION", OdbcType.Char)
                da_Recommendations.UpdateCommand.Parameters(12).SourceColumn = "RECOMMENDATION"
                '17. RATIONALE, 
                da_Recommendations.UpdateCommand.Parameters.Add("@RATIONALE", OdbcType.Char)
                da_Recommendations.UpdateCommand.Parameters(13).SourceColumn = "RATIONALE"
                '18. BHVPLN_KEY, 
                da_Recommendations.UpdateCommand.Parameters.Add("@BHVPLN_KEY", OdbcType.Int)
                da_Recommendations.UpdateCommand.Parameters(14).SourceColumn = "BHVPLN_KEY"
                '19. RECOMEND_KEY 
                da_Recommendations.UpdateCommand.Parameters.Add("@RECOMEND_KEY", OdbcType.Int)
                da_Recommendations.UpdateCommand.Parameters(15).SourceColumn = "RECOMEND_KEY"
                da_Recommendations.UpdateCommand.Transaction = da_Recommendations.InsertCommand.Transaction
            End Try
            Try
                da_Recommendations.DeleteCommand = cb.GetDeleteCommand()
            Catch ex As Exception
                da_Recommendations.DeleteCommand = New OdbcCommand("DELETE Recommendations WHERE RECOMEND_KEY = ?", Recommendations_Connection)
                da_Recommendations.DeleteCommand.Parameters.Add("@RECOMEND_KEY", OdbcType.Int)
                da_Recommendations.DeleteCommand.Parameters(0).Value = "RECOMEND_KEY"
                da_Recommendations.DeleteCommand.Transaction = da_Recommendations.InsertCommand.Transaction
            End Try
        Catch ex As Exception
            MsgBox("Error: Unable to access Recommendations - " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Recommendations")
        End Try


    End Sub
    Private Function Get_Recommendations_Connection() As OdbcConnection
        Try
            Recommendations_Connection.Open()
            Recommendations_Cmd = Recommendations_Connection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection for Recommendations table" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return Recommendations_Connection
    End Function
    Private Sub Recommendations_Enabler(ByRef param As Boolean)
        With AssessorForm
            .ComboBox1.Enabled = param
            .ComboBox2.Enabled = param
            If param Then
                .HTextBox4.ReadOnly = False
                .HTextBox4.BackColor = ActiveBackColor
                .HTextBox4.ForeColor = ActiveForeColor
                .HTextBox5.ReadOnly = False
                .HTextBox5.BackColor = ActiveBackColor
                .HTextBox5.ForeColor = ActiveForeColor
            Else
                .HTextBox4.ReadOnly = True
                .HTextBox4.BackColor = DisabledBackColor
                .HTextBox4.ForeColor = DisabledForeColor
                .HTextBox5.ReadOnly = True
                .HTextBox5.BackColor = DisabledBackColor
                .HTextBox5.ForeColor = DisabledForeColor
            End If
        End With 'AssessorForm
    End Sub
    Private Sub Strengths_Enabler(ByRef param As Boolean)
        With AssessorForm
            If param Then
                .HTextBox1.ReadOnly = False
                .HTextBox1.BackColor = ActiveBackColor
                .HTextBox1.ForeColor = ActiveForeColor
            Else
                .HTextBox1.ReadOnly = True
                .HTextBox1.BackColor = DisabledBackColor
                .HTextBox1.ForeColor = DisabledForeColor
            End If
        End With
    End Sub
    Private Sub Needs_Enabler(ByRef param As Boolean)
        With AssessorForm
            If param Then
                .HTextBox3.ReadOnly = False
                .HTextBox3.BackColor = ActiveBackColor
                .HTextBox3.ForeColor = ActiveForeColor
            Else
                .HTextBox3.ReadOnly = True
                .HTextBox3.BackColor = DisabledBackColor
                .HTextBox3.ForeColor = DisabledForeColor
            End If
        End With
    End Sub
    Private Sub SetUpDatagrid1Buttons()

        With AssessorForm
            g1_ButtonCount = 0
            If has_g1_Insert Then
                g1_ButtonCount = g1_ButtonCount + 1
            End If
            If has_g1_Edit Then
                g1_ButtonCount = g1_ButtonCount + 1
            End If
            If has_g1_Delete Then
                g1_ButtonCount = g1_ButtonCount + 1
            End If
            If has_g1_Options Then
                g1_ButtonCount = g1_ButtonCount + 1
            End If
            If has_g1_Custom Then
                g1_ButtonCount = g1_ButtonCount + 1
            End If
            .g1_Insert.Top = .DataGrid1.Top + .DataGrid1.Height
            .g1_Edit.Top = .DataGrid1.Top + .DataGrid1.Height
            .g1_Delete.Top = .DataGrid1.Top + .DataGrid1.Height
            .g1_Options.Top = .DataGrid1.Top + .DataGrid1.Height
            .g1_Custom.Top = .DataGrid1.Top + .DataGrid1.Height
            .g1_OK.Top = .DataGrid1.Top + .DataGrid1.Height
            .g1_Cancel.Top = .DataGrid1.Top + .DataGrid1.Height
            ratio = (100 / g1_ButtonCount) * 0.01
            If has_g1_Insert Then
                .g1_Insert.Width = .DataGrid1.Width * ratio
                .g1_Insert.Left = .DataGrid1.Left
                If has_g1_Edit Then
                    .g1_Edit.Width = .DataGrid1.Width * ratio
                    .g1_Edit.Left = .g1_Insert.Left + .g1_Insert.Width
                    If has_g1_Delete Then
                        .g1_Delete.Width = .DataGrid1.Width * ratio
                        .g1_Delete.Left = .g1_Edit.Left + .g1_Edit.Width
                        If has_g1_Options Then
                            .g1_Options.Width = .DataGrid1.Width * ratio
                            .g1_Options.Left = .g1_Delete.Left + .g1_Delete.Width
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .g1_Options.Left + .g1_Options.Width
                            End If
                        Else
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .g1_Delete.Left + .g1_Delete.Width
                            End If
                        End If
                    Else
                        If has_g1_Options Then
                            .g1_Options.Width = .DataGrid1.Width * ratio
                            .g1_Options.Left = .g1_Edit.Left + .g1_Edit.Width
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .g1_Options.Left + .g1_Options.Width
                            End If
                        Else
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .g1_Edit.Left + .g1_Edit.Width
                            End If
                        End If
                    End If
                Else
                    If has_g1_Delete Then
                        .g1_Delete.Width = .DataGrid1.Width * ratio
                        .g1_Delete.Left = .g1_Insert.Left + .g1_Insert.Width
                        If has_g1_Options Then
                            .g1_Options.Width = .DataGrid1.Width * ratio
                            .g1_Options.Left = .g1_Delete.Left + .g1_Delete.Width
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .g1_Options.Left + .g1_Options.Width
                            End If
                        Else
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .g1_Delete.Left + .g1_Delete.Width
                            End If
                        End If
                    Else
                        If has_g1_Options Then
                            .g1_Options.Width = .DataGrid1.Width * ratio
                            .g1_Options.Left = .g1_Insert.Left + .g1_Insert.Width
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .g1_Options.Left + .g1_Options.Width
                            End If
                        Else
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .g1_Insert.Left + .g1_Insert.Width
                            End If
                        End If
                    End If
                End If
            Else
                If has_g1_Edit Then
                    .g1_Edit.Width = .DataGrid1.Width * ratio
                    .g1_Edit.Left = .DataGrid1.Left
                    If has_g1_Delete Then
                        .g1_Delete.Width = .DataGrid1.Width * ratio
                        .g1_Delete.Left = .g1_Edit.Left + .g1_Edit.Width
                        If has_g1_Options Then
                            .g1_Options.Width = .DataGrid1.Width * ratio
                            .g1_Options.Left = .g1_Delete.Left + .g1_Delete.Width
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .g1_Options.Left + .g1_Options.Width
                            End If
                        Else
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .g1_Delete.Left + .g1_Delete.Width
                            End If
                        End If
                    Else
                        If has_g1_Options Then
                            .g1_Options.Width = .DataGrid1.Width * ratio
                            .g1_Options.Left = .g1_Edit.Left + .g1_Edit.Width
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .g1_Options.Left + .g1_Options.Width
                            End If
                        Else
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .g1_Edit.Left + .g1_Edit.Width
                            End If
                        End If
                    End If
                Else
                    If has_g1_Delete Then
                        .g1_Delete.Width = .DataGrid1.Width * ratio
                        .g1_Delete.Left = .DataGrid1.Left
                        If has_g1_Options Then
                            .g1_Options.Width = .DataGrid1.Width * ratio
                            .g1_Options.Left = .g1_Delete.Left + .g1_Delete.Width
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .g1_Options.Left + .g1_Options.Width
                            End If
                        Else
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .g1_Delete.Left + .g1_Delete.Width
                            End If
                        End If
                    Else
                        If has_g1_Options Then
                            .g1_Options.Width = .DataGrid1.Width * ratio
                            .g1_Options.Left = .DataGrid1.Left
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .g1_Options.Left + .g1_Options.Width
                            End If
                        Else
                            If has_g1_Custom Then
                                .g1_Custom.Width = .DataGrid1.Width * ratio
                                .g1_Custom.Left = .DataGrid1.Left
                            End If
                        End If
                    End If
                End If
            End If
            .g1_OK.Width = .DataGrid1.Width * 0.5
            .g1_Cancel.Width = .g1_OK.Width
            .g1_OK.Left = .DataGrid1.Left
            .g1_Cancel.Left = .g1_OK.Left + .g1_OK.Width
            .g1_Insert.Visible = has_g1_Insert
            .g1_Edit.Visible = has_g1_Edit
            .g1_Delete.Visible = has_g1_Delete
            .g1_Options.Visible = has_g1_Options
            .g1_Custom.Visible = has_g1_Custom
            .g1_OK.Visible = False
            .g1_Cancel.Visible = False
            .g1_Insert.Enabled = permitted("Strengths", "Insert")
            .g1_Edit.Enabled = permitted("Strengths", "Update")
            .g1_Delete.Enabled = permitted("Strengths", "Delete")

        End With 'AssessorForm
    End Sub
    Private Sub SetUpDatagrid2Buttons()

        With AssessorForm
            g2_ButtonCount = 0
            If has_g2_Insert Then
                g2_ButtonCount = g2_ButtonCount + 1
            End If
            If has_g2_Edit Then
                g2_ButtonCount = g2_ButtonCount + 1
            End If
            If has_g2_Delete Then
                g2_ButtonCount = g2_ButtonCount + 1
            End If
            If has_g2_Options Then
                g2_ButtonCount = g2_ButtonCount + 1
            End If
            If has_g2_Custom Then
                g2_ButtonCount = g2_ButtonCount + 1
            End If
            .g2_Insert.Top = .DataGrid2.Top + .DataGrid2.Height
            .g2_Edit.Top = .DataGrid2.Top + .DataGrid2.Height
            .g2_Delete.Top = .DataGrid2.Top + .DataGrid2.Height
            .g2_Options.Top = .DataGrid2.Top + .DataGrid2.Height
            .g2_Custom.Top = .DataGrid2.Top + .DataGrid2.Height
            .g2_OK.Top = .DataGrid2.Top + .DataGrid2.Height
            .g2_Cancel.Top = .DataGrid2.Top + .DataGrid2.Height
            ratio = (100 / g2_ButtonCount) * 0.01
            If has_g2_Insert Then
                .g2_Insert.Width = .DataGrid2.Width * ratio
                .g2_Insert.Left = .DataGrid2.Left
                If has_g2_Edit Then
                    .g2_Edit.Width = .DataGrid2.Width * ratio
                    .g2_Edit.Left = .g2_Insert.Left + .g2_Insert.Width
                    If has_g2_Delete Then
                        .g2_Delete.Width = .DataGrid2.Width * ratio
                        .g2_Delete.Left = .g2_Edit.Left + .g2_Edit.Width
                        If has_g2_Options Then
                            .g2_Options.Width = .DataGrid2.Width * ratio
                            .g2_Options.Left = .g2_Delete.Left + .g2_Delete.Width
                            If has_g2_Custom Then
                                .g2_Custom.Width = .DataGrid2.Width * ratio
                                .g2_Custom.Left = .g2_Options.Left + .g2_Options.Width
                            End If
                        Else
                            If has_g2_Custom Then
                                .g2_Custom.Width = .DataGrid2.Width * ratio
                                .g2_Custom.Left = .g2_Delete.Left + .g2_Delete.Width
                            End If
                        End If
                    Else
                        If has_g2_Options Then
                            .g2_Options.Width = .DataGrid2.Width * ratio
                            .g2_Options.Left = .g2_Edit.Left + .g2_Edit.Width
                            If has_g2_Custom Then
                                .g2_Custom.Width = .DataGrid2.Width * ratio
                                .g2_Custom.Left = .g2_Options.Left + .g2_Options.Width
                            End If
                        Else
                            If has_g2_Custom Then
                                .g2_Custom.Width = .DataGrid2.Width * ratio
                                .g2_Custom.Left = .g2_Edit.Left + .g2_Edit.Width
                            End If
                        End If
                    End If
                Else
                    If has_g2_Delete Then
                        .g2_Delete.Width = .DataGrid2.Width * ratio
                        .g2_Delete.Left = .g2_Insert.Left + .g2_Insert.Width
                        If has_g2_Options Then
                            .g2_Options.Width = .DataGrid2.Width * ratio
                            .g2_Options.Left = .g2_Delete.Left + .g2_Delete.Width
                            If has_g2_Custom Then
                                .g2_Custom.Width = .DataGrid2.Width * ratio
                                .g2_Custom.Left = .g2_Options.Left + .g2_Options.Width
                            End If
                        Else
                            If has_g2_Custom Then
                                .g2_Custom.Width = .DataGrid2.Width * ratio
                                .g2_Custom.Left = .g2_Delete.Left + .g2_Delete.Width
                            End If
                        End If
                    Else
                        If has_g2_Options Then
                            .g2_Options.Width = .DataGrid2.Width * ratio
                            .g2_Options.Left = .g2_Insert.Left + .g2_Insert.Width
                            If has_g2_Custom Then
                                .g2_Custom.Width = .DataGrid2.Width * ratio
                                .g2_Custom.Left = .g2_Options.Left + .g2_Options.Width
                            End If
                        Else
                            If has_g2_Custom Then
                                .g2_Custom.Width = .DataGrid2.Width * ratio
                                .g2_Custom.Left = .g2_Insert.Left + .g2_Insert.Width
                            End If
                        End If
                    End If
                End If
            Else
                If has_g2_Edit Then
                    .g2_Edit.Width = .DataGrid2.Width * ratio
                    .g2_Edit.Left = .DataGrid2.Left
                    If has_g2_Delete Then
                        .g2_Delete.Width = .DataGrid2.Width * ratio
                        .g2_Delete.Left = .g2_Edit.Left + .g2_Edit.Width
                        If has_g2_Options Then
                            .g2_Options.Width = .DataGrid2.Width * ratio
                            .g2_Options.Left = .g2_Delete.Left + .g2_Delete.Width
                            If has_g2_Custom Then
                                .g2_Custom.Width = .DataGrid2.Width * ratio
                                .g2_Custom.Left = .g2_Options.Left + .g2_Options.Width
                            End If
                        Else
                            If has_g2_Custom Then
                                .g2_Custom.Width = .DataGrid2.Width * ratio
                                .g2_Custom.Left = .g2_Delete.Left + .g2_Delete.Width
                            End If
                        End If
                    Else
                        If has_g2_Options Then
                            .g2_Options.Width = .DataGrid2.Width * ratio
                            .g2_Options.Left = .g2_Edit.Left + .g2_Edit.Width
                            If has_g2_Custom Then
                                .g2_Custom.Width = .DataGrid2.Width * ratio
                                .g2_Custom.Left = .g2_Options.Left + .g2_Options.Width
                            End If
                        Else
                            If has_g2_Custom Then
                                .g2_Custom.Width = .DataGrid2.Width * ratio
                                .g2_Custom.Left = .g2_Edit.Left + .g2_Edit.Width
                            End If
                        End If
                    End If
                Else
                    If has_g2_Delete Then
                        .g2_Delete.Width = .DataGrid2.Width * ratio
                        .g2_Delete.Left = .DataGrid2.Left
                        If has_g2_Options Then
                            .g2_Options.Width = .DataGrid2.Width * ratio
                            .g2_Options.Left = .g2_Delete.Left + .g2_Delete.Width
                            If has_g2_Custom Then
                                .g2_Custom.Width = .DataGrid2.Width * ratio
                                .g2_Custom.Left = .g2_Options.Left + .g2_Options.Width
                            End If
                        Else
                            If has_g2_Custom Then
                                .g2_Custom.Width = .DataGrid2.Width * ratio
                                .g2_Custom.Left = .g2_Delete.Left + .g2_Delete.Width
                            End If
                        End If
                    Else
                        If has_g2_Options Then
                            .g2_Options.Width = .DataGrid2.Width * ratio
                            .g2_Options.Left = .DataGrid2.Left
                            If has_g2_Custom Then
                                .g2_Custom.Width = .DataGrid2.Width * ratio
                                .g2_Custom.Left = .g2_Options.Left + .g2_Options.Width
                            End If
                        Else
                            If has_g2_Custom Then
                                .g2_Custom.Width = .DataGrid2.Width * ratio
                                .g2_Custom.Left = .DataGrid2.Left
                            End If
                        End If
                    End If
                End If
            End If
            .g2_OK.Width = .DataGrid2.Width * 0.5
            .g2_Cancel.Width = .g2_OK.Width
            .g2_OK.Left = .DataGrid2.Left
            .g2_Cancel.Left = .g2_OK.Left + .g2_OK.Width
            .g2_Insert.Visible = has_g2_Insert
            .g2_Edit.Visible = has_g2_Edit
            .g2_Delete.Visible = has_g2_Delete
            .g2_Options.Visible = has_g2_Options
            .g2_Custom.Visible = has_g2_Custom
            .g2_OK.Visible = False
            .g2_Cancel.Visible = False
            .g2_Insert.Enabled = permitted("Needs", "Insert")
            .g2_Edit.Enabled = permitted("Needs", "Update")
            .g2_Delete.Enabled = permitted("Needs", "Delete")

        End With 'AssessorForm
    End Sub
    Private Sub SetUpDatagrid3Buttons()

        With AssessorForm
            g3_ButtonCount = 0
            If has_g3_Insert Then
                g3_ButtonCount = g3_ButtonCount + 1
            End If
            If has_g3_Edit Then
                g3_ButtonCount = g3_ButtonCount + 1
            End If
            If has_g3_Delete Then
                g3_ButtonCount = g3_ButtonCount + 1
            End If
            If has_g3_Options Then
                g3_ButtonCount = g3_ButtonCount + 1
            End If
            If has_g3_Custom Then
                g3_ButtonCount = g3_ButtonCount + 1
            End If
            .g3_Insert.Top = .DataGrid3.Top + .DataGrid3.Height
            .g3_Edit.Top = .DataGrid3.Top + .DataGrid3.Height
            .g3_Delete.Top = .DataGrid3.Top + .DataGrid3.Height
            .g3_Options.Top = .DataGrid3.Top + .DataGrid3.Height
            .g3_Custom.Top = .DataGrid3.Top + .DataGrid3.Height
            .g3_OK.Top = .DataGrid3.Top + .DataGrid3.Height
            .g3_Cancel.Top = .DataGrid3.Top + .DataGrid3.Height
            ratio = (100 / g3_ButtonCount) * 0.01
            If has_g3_Insert Then
                .g3_Insert.Width = .DataGrid3.Width * ratio
                .g3_Insert.Left = .DataGrid3.Left
                If has_g3_Edit Then
                    .g3_Edit.Width = .DataGrid3.Width * ratio
                    .g3_Edit.Left = .g3_Insert.Left + .g3_Insert.Width
                    If has_g3_Delete Then
                        .g3_Delete.Width = .DataGrid3.Width * ratio
                        .g3_Delete.Left = .g3_Edit.Left + .g3_Edit.Width
                        If has_g3_Options Then
                            .g3_Options.Width = .DataGrid3.Width * ratio
                            .g3_Options.Left = .g3_Delete.Left + .g3_Delete.Width
                            If has_g3_Custom Then
                                .g3_Custom.Width = .DataGrid3.Width * ratio
                                .g3_Custom.Left = .g3_Options.Left + .g3_Options.Width
                            End If
                        Else
                            If has_g3_Custom Then
                                .g3_Custom.Width = .DataGrid3.Width * ratio
                                .g3_Custom.Left = .g3_Delete.Left + .g3_Delete.Width
                            End If
                        End If
                    Else
                        If has_g3_Options Then
                            .g3_Options.Width = .DataGrid3.Width * ratio
                            .g3_Options.Left = .g3_Edit.Left + .g3_Edit.Width
                            If has_g3_Custom Then
                                .g3_Custom.Width = .DataGrid3.Width * ratio
                                .g3_Custom.Left = .g3_Options.Left + .g3_Options.Width
                            End If
                        Else
                            If has_g3_Custom Then
                                .g3_Custom.Width = .DataGrid3.Width * ratio
                                .g3_Custom.Left = .g3_Edit.Left + .g3_Edit.Width
                            End If
                        End If
                    End If
                Else
                    If has_g3_Delete Then
                        .g3_Delete.Width = .DataGrid3.Width * ratio
                        .g3_Delete.Left = .g3_Insert.Left + .g3_Insert.Width
                        If has_g3_Options Then
                            .g3_Options.Width = .DataGrid3.Width * ratio
                            .g3_Options.Left = .g3_Delete.Left + .g3_Delete.Width
                            If has_g3_Custom Then
                                .g3_Custom.Width = .DataGrid3.Width * ratio
                                .g3_Custom.Left = .g3_Options.Left + .g3_Options.Width
                            End If
                        Else
                            If has_g3_Custom Then
                                .g3_Custom.Width = .DataGrid3.Width * ratio
                                .g3_Custom.Left = .g3_Delete.Left + .g3_Delete.Width
                            End If
                        End If
                    Else
                        If has_g3_Options Then
                            .g3_Options.Width = .DataGrid3.Width * ratio
                            .g3_Options.Left = .g3_Insert.Left + .g3_Insert.Width
                            If has_g3_Custom Then
                                .g3_Custom.Width = .DataGrid3.Width * ratio
                                .g3_Custom.Left = .g3_Options.Left + .g3_Options.Width
                            End If
                        Else
                            If has_g3_Custom Then
                                .g3_Custom.Width = .DataGrid3.Width * ratio
                                .g3_Custom.Left = .g3_Insert.Left + .g3_Insert.Width
                            End If
                        End If
                    End If
                End If
            Else
                If has_g3_Edit Then
                    .g3_Edit.Width = .DataGrid3.Width * ratio
                    .g3_Edit.Left = .DataGrid3.Left
                    If has_g3_Delete Then
                        .g3_Delete.Width = .DataGrid3.Width * ratio
                        .g3_Delete.Left = .g3_Edit.Left + .g3_Edit.Width
                        If has_g3_Options Then
                            .g3_Options.Width = .DataGrid3.Width * ratio
                            .g3_Options.Left = .g3_Delete.Left + .g3_Delete.Width
                            If has_g3_Custom Then
                                .g3_Custom.Width = .DataGrid3.Width * ratio
                                .g3_Custom.Left = .g3_Options.Left + .g3_Options.Width
                            End If
                        Else
                            If has_g3_Custom Then
                                .g3_Custom.Width = .DataGrid3.Width * ratio
                                .g3_Custom.Left = .g3_Delete.Left + .g3_Delete.Width
                            End If
                        End If
                    Else
                        If has_g3_Options Then
                            .g3_Options.Width = .DataGrid3.Width * ratio
                            .g3_Options.Left = .g3_Edit.Left + .g3_Edit.Width
                            If has_g3_Custom Then
                                .g3_Custom.Width = .DataGrid3.Width * ratio
                                .g3_Custom.Left = .g3_Options.Left + .g3_Options.Width
                            End If
                        Else
                            If has_g3_Custom Then
                                .g3_Custom.Width = .DataGrid3.Width * ratio
                                .g3_Custom.Left = .g3_Edit.Left + .g3_Edit.Width
                            End If
                        End If
                    End If
                Else
                    If has_g3_Delete Then
                        .g3_Delete.Width = .DataGrid3.Width * ratio
                        .g3_Delete.Left = .DataGrid3.Left
                        If has_g3_Options Then
                            .g3_Options.Width = .DataGrid3.Width * ratio
                            .g3_Options.Left = .g3_Delete.Left + .g3_Delete.Width
                            If has_g3_Custom Then
                                .g3_Custom.Width = .DataGrid3.Width * ratio
                                .g3_Custom.Left = .g3_Options.Left + .g3_Options.Width
                            End If
                        Else
                            If has_g3_Custom Then
                                .g3_Custom.Width = .DataGrid3.Width * ratio
                                .g3_Custom.Left = .g3_Delete.Left + .g3_Delete.Width
                            End If
                        End If
                    Else
                        If has_g3_Options Then
                            .g3_Options.Width = .DataGrid3.Width * ratio
                            .g3_Options.Left = .DataGrid3.Left
                            If has_g3_Custom Then
                                .g3_Custom.Width = .DataGrid3.Width * ratio
                                .g3_Custom.Left = .g3_Options.Left + .g3_Options.Width
                            End If
                        Else
                            If has_g3_Custom Then
                                .g3_Custom.Width = .DataGrid3.Width * ratio
                                .g3_Custom.Left = .DataGrid3.Left
                            End If
                        End If
                    End If
                End If
            End If
            .g3_OK.Width = .DataGrid3.Width * 0.5
            .g3_Cancel.Width = .g3_OK.Width
            .g3_OK.Left = .DataGrid3.Left
            .g3_Cancel.Left = .g3_OK.Left + .g3_OK.Width
            .g3_Insert.Visible = has_g3_Insert
            .g3_Edit.Visible = has_g3_Edit
            .g3_Delete.Visible = has_g3_Delete
            .g3_Options.Visible = has_g3_Options
            .g3_Custom.Visible = has_g3_Custom
            .g3_OK.Visible = False
            .g3_Cancel.Visible = False
            .g3_Insert.Enabled = permitted("Recommendations", "Insert")
            .g3_Edit.Enabled = permitted("Recommendations", "Update")
            .g3_Delete.Enabled = permitted("Recommendations", "Delete")

        End With 'AssessorForm
    End Sub
    Private Sub GetQuestionsAndAnswers()
        Dim tq As String

        With AssessorForm
            .Assessment_Key = mAssessment_key
            .Asmdone_Key = mAsmdone_key
            .ServObj_Key = mServObj_key
            .Strength_Prefix = ""
            .Need_Prefix = ""
            tq = "select strennum, weaknum from sysinfo"
            Try
                Dim da_SysInfo As New OdbcDataAdapter
                Dim ds_SysInfo As New DataSet
                Stuff_Cmd.CommandText = tq
                da_SysInfo.SelectCommand = Stuff_Cmd
                da_SysInfo.Fill(ds_SysInfo, "sysinfo")
                If ds_SysInfo.Tables(0).Rows.Count > 0 Then
                    .StrenNum = ds_SysInfo.Tables(0).Rows(0)(0)
                    .NeedNum = ds_SysInfo.Tables(0).Rows(0)(1)
                End If
            Catch ex As Exception
                .StrenNum = 0
                .NeedNum = 0
            End Try
            '0. title, 
            '1. eval_stren, 
            '2. eval_need, 
            '3. strength_prefix, 
            '4. need_prefix, 
            '5. evaluate 
            tq = "select title, eval_stren, eval_need, strength_prefix, need_prefix, evaluate from assessments where assessment_key=" + .Assessment_Key.ToString.Trim
            Try
                Stuff_Cmd.CommandText = tq
                Dim da_Assessments As New OdbcDataAdapter
                Dim ds_Assessments As New DataSet
                da_Assessments.SelectCommand = Stuff_Cmd
                da_Assessments.Fill(ds_Assessments, "assessments")
                If ds_Assessments.Tables(0).Rows.Count > 0 Then
                    AssessTitle = ds_Assessments.Tables(0).Rows(0)(0).trim
                    Strength_Prefix = ds_Assessments.Tables(0).Rows(0)(3).trim
                    Need_Prefix = ds_Assessments.Tables(0).Rows(0)(4).trim
                    .Text = ds_Assessments.Tables(0).Rows(0)(0).trim + " - " + openfirst + IIf(openmiddle.Trim.Length > 0, " " + openmiddle.Trim + " ", " ") + openlast
                    'Assessment_Title = ds_Assessments.Tables(0).Rows(0)(0).trim
                    tq = "select section_key, sectioname, notes, eval_stren, eval_need, evaluate from assess_section where assessment_key=" + .Assessment_Key.ToString.Trim + " order by sequence"
                    Try
                        Stuff_Cmd.CommandText = tq
                        Dim da_AssessSection As New OdbcDataAdapter
                        Dim ds_AssessSection As New DataSet
                        da_AssessSection.SelectCommand = Stuff_Cmd
                        da_AssessSection.Fill(ds_AssessSection, "AssessSection")
                        '.QuestKey(0) = 0
                        '.QuestSectKey(0) = 0
                        '.QuesText(0) = ""
                        '.questanswer(0, 0) = ""
                        '.questanswer(0, 1) = ""
                        '.QuestControl(0) = 0 'System.DBNull.Value
                        Sections(0).SectionKey = 0 'Sections(0, 0) = 0
                        Sections(0).SectionNumber = 0 'Sections(0, 1) = 1
                        Sections(0).StartRow = 0 'sections(0, 2) = 0
                        Sections(0).EndRow = 0 'sections(0, 3) = 0
                        Dim z As Integer = 0
                        Dim maxques As Integer = 2
                        thissect = 0
                        Dim thissectlen As Integer = 0
                        Dim currquest As Integer = 1
                        If ds_AssessSection.Tables(0).Rows.Count > 0 Then 'Not oAssessSection.eof Then
                            Dim SecKtr As Integer
                            ReDim Sections(ds_AssessSection.Tables(0).Rows.Count - 1)
                            For SecKtr = 0 To ds_AssessSection.Tables(0).Rows.Count - 1 'Do While Not oAssessSection.eof
                                thissect = thissect + 1
                                '0. section_key, 
                                '1. sectioname, 
                                '2. notes, 
                                '3. eval_stren, 
                                '4. eval_need, 
                                '5. evaluate 
                                '* array colums Sectionkey, section number, startrow, endrow, section name, asection_key, cumulative score, cumulative possible score, reserved asection_key
                                Sections(SecKtr).SectionKey = ds_AssessSection.Tables(0).Rows(SecKtr)(0) '.sections[thissect,1]=oAssessSection.fields("section_key").value
                                Sections(SecKtr).SectionNumber = thissect '.sections[thissect,2]=thissect
                                Sections(SecKtr).StartRow = currquest '.sections[thissect,3]=currquest
                                Sections(SecKtr).EndRow = 0
                                Sections(SecKtr).SectionName = ds_AssessSection.Tables(0).Rows(SecKtr)(1) '.sections[thissect,5]=oAssessSection.fields("sectioname").value
                                Sections(SecKtr).aSectionKey = 0 '.sections[thissect,6]=0
                                Sections(SecKtr).Score = 0 '.sections[thissect,7]=0
                                Sections(SecKtr).PossibleScore = 0 '.sections[thissect,8]=0
                                Sections(SecKtr).ReservedaSectionKey = 0 '.sections[thissect,9]=0
                                tq = "select quest_text, quest_type, quest_key, eval_stren, eval_need, evaluate, section_key from assessques where section_key=" + ds_AssessSection.Tables(0).Rows(z)(0).ToString.Trim + " order by sequence" 'LTrim(Str(oAssessSection.fields("section_key").value)) + " order by sequence"
                                Try
                                    Stuff_Cmd.CommandText = tq
                                    Dim da_AssessQues As New OdbcDataAdapter
                                    Dim ds_AssessQues As New DataSet
                                    da_AssessQues.SelectCommand = Stuff_Cmd
                                    da_AssessQues.Fill(ds_AssessQues, "AssessQues")
                                    If ds_AssessQues.Tables(0).Rows.Count > 0 Then
                                        ReDim Preserve Assessment(ds_AssessQues.Tables(0).Rows.Count - 1)
                                        'ReDim Evaluate(ds_AssessQues.Tables(0).Rows.Count - 1)
                                        'ReDim Eval_Stren(ds_AssessQues.Tables(0).Rows.Count - 1)
                                        'ReDim Eval_Need(ds_AssessQues.Tables(0).Rows.Count - 1)
                                        'ReDim QuestKey(ds_AssessQues.Tables(0).Rows.Count - 1)
                                        'ReDim QuestSectKey(ds_AssessQues.Tables(0).Rows.Count - 1)
                                        'ReDim QuesText(ds_AssessQues.Tables(0).Rows.Count - 1)
                                        'ReDim questanswer(ds_AssessQues.Tables(0).Rows.Count - 1, maxques)
                                        'ReDim QuestControl(ds_AssessQues.Tables(0).Rows.Count - 1)
                                        For AssessQuesKtr = 0 To ds_AssessQues.Tables(0).Rows.Count - 1 'Do While Not oAssessQues.eof
                                            Assessment(AssessQuesKtr).Evaluate = False
                                            Assessment(AssessQuesKtr).Eval_Stren = 0
                                            Assessment(AssessQuesKtr).Eval_Need = 0
                                            Sections(SecKtr).SectionKey = ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(6) '[thissect,1]=oAssessQues.fields("section_key").value
                                            thissectlen = thissectlen + 1
                                            Assessment(AssessQuesKtr).QuesText = ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(0) 'oAssessQues.fields("quest_text").value)
                                            Assessment(AssessQuesKtr).QuestKey = ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(2) 'oAssessQues.fields("quest_key").value)
                                            Assessment(AssessQuesKtr).QuestSectKey = ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(6) 'oAssessQues.fields("section_key").value)

                                            'If Not oAssessQues.fields("quest_type").value = "Multiple Choice" Then
                                            If Not ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(1) = "Multiple Choice" Then
                                                Assessment(AssessQuesKtr).Evaluate = ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(5) 'oAssessQues.fields("evaluate").value)
                                            Else
                                                tq = "select answertext,pointvalue,answer_key from asposanswr where quest_key=" + Assessment(AssessQuesKtr).QuestKey.ToString.Trim + " order by sequence"
                                                Dim AnswerFound As Boolean = False
                                                Dim da_Asposanswr As New OdbcDataAdapter
                                                Dim ds_Asposanswr As New DataSet
                                                Try
                                                    Stuff_Cmd.CommandText = tq
                                                    da_Asposanswr.SelectCommand = Stuff_Cmd
                                                    da_Asposanswr.Fill(ds_Asposanswr, "Asposanswr")
                                                    If ds_Asposanswr.Tables(0).Rows.Count > 0 Then
                                                        AnswerFound = True
                                                        Dim a As Integer
                                                        If Assessment(AssessQuesKtr).PosAnswers Is Nothing Then
                                                            a = 0
                                                            ReDim Assessment(AssessQuesKtr).PosAnswers(ds_Asposanswr.Tables(0).Rows.Count - 1)
                                                        Else
                                                            a = Assessment(AssessQuesKtr).PosAnswers.GetUpperBound(0) + 1
                                                            ReDim Preserve Assessment(AssessQuesKtr).PosAnswers(Assessment(AssessQuesKtr).PosAnswers.GetUpperBound(0) + ds_Asposanswr.Tables(0).Rows.Count)
                                                        End If
                                                        Dim aKtr As Integer
                                                        For aKtr = 0 To ds_Asposanswr.Tables(0).Rows.Count - 1
                                                            Assessment(AssessQuesKtr).PosAnswers(aKtr + a).AnswerText = ds_Asposanswr.Tables(0).Rows(aKtr)(0)
                                                            Assessment(AssessQuesKtr).PosAnswers(aKtr + a).AnswerKey = ds_Asposanswr.Tables(0).Rows(aKtr)(2)
                                                            Assessment(AssessQuesKtr).PosAnswers(aKtr + a).PointValue = ds_Asposanswr.Tables(0).Rows(aKtr)(1)
                                                            Assessment(AssessQuesKtr).PosAnswers(aKtr + a).QuestKey = Assessment(AssessQuesKtr).QuestKey
                                                        Next
                                                    End If
                                                Catch ex As Exception
                                                    AnswerFound = False
                                                End Try
                                                If Not AnswerFound Then 'oAsposanswr.eof Then
                                                    ds_Asposanswr.Clear()
                                                    tq = "select answertext,pointvalue,answer_key from asposanswr where section_key=" + Assessment(AssessQuesKtr).QuestSectKey.ToString.Trim + " order by sequence"
                                                    Try
                                                        Stuff_Cmd.CommandText = tq
                                                        da_Asposanswr.SelectCommand = Stuff_Cmd
                                                        da_Asposanswr.Fill(ds_Asposanswr, "Asposanswr")
                                                    Catch ex As Exception
                                                    End Try
                                                    If ds_Asposanswr.Tables(0).Rows.Count > 0 Then
                                                        Dim a As Integer
                                                        If Assessment(AssessQuesKtr).PosAnswers Is Nothing Then
                                                            a = 0
                                                            ReDim Assessment(AssessQuesKtr).PosAnswers(ds_Asposanswr.Tables(0).Rows.Count - 1)
                                                        Else
                                                            a = Assessment(AssessQuesKtr).PosAnswers.GetUpperBound(0) + 1
                                                            ReDim Preserve Assessment(AssessQuesKtr).PosAnswers(Assessment(AssessQuesKtr).PosAnswers.GetUpperBound(0) + ds_Asposanswr.Tables(0).Rows.Count)
                                                        End If
                                                        Dim aKtr As Integer
                                                        For aKtr = 0 To ds_Asposanswr.Tables(0).Rows.Count - 1
                                                            Assessment(AssessQuesKtr).PosAnswers(aKtr + a).AnswerText = ds_Asposanswr.Tables(0).Rows(aKtr)(0)
                                                            Assessment(AssessQuesKtr).PosAnswers(aKtr + a).AnswerKey = ds_Asposanswr.Tables(0).Rows(aKtr)(2)
                                                            Assessment(AssessQuesKtr).PosAnswers(aKtr + a).PointValue = ds_Asposanswr.Tables(0).Rows(aKtr)(1)
                                                            Assessment(AssessQuesKtr).PosAnswers(aKtr + a).QuestKey = Assessment(AssessQuesKtr).QuestKey
                                                        Next
                                                        Assessment(AssessQuesKtr).Evaluate = ds_AssessSection.Tables(0).Rows(SecKtr)(5) 'oAssessSection.fields("evaluate").value
                                                        Assessment(AssessQuesKtr).Eval_Stren = ds_AssessSection.Tables(0).Rows(SecKtr)(3) 'oAssessSection.fields("eval_stren").value
                                                        Assessment(AssessQuesKtr).Eval_Need = ds_AssessSection.Tables(0).Rows(SecKtr)(4) 'oAssessSection.fields("eval_need").value
                                                    Else
                                                        ds_Asposanswr.Clear()
                                                        tq = "select answertext,pointvalue,answer_key from asposanswr where assessment_key=" + .Assessment_Key.ToString.Trim + " order by sequence"
                                                        Try
                                                            Stuff_Cmd.CommandText = tq
                                                            da_Asposanswr.SelectCommand = Stuff_Cmd
                                                            da_Asposanswr.Fill(ds_Asposanswr, "Asposanswr")
                                                        Catch ex As Exception
                                                        End Try
                                                        If ds_Asposanswr.Tables(0).Rows.Count > 0 Then
                                                            Dim a As Integer
                                                            If Assessment(AssessQuesKtr).PosAnswers Is Nothing Then
                                                                a = 0
                                                                ReDim Assessment(AssessQuesKtr).PosAnswers(ds_Asposanswr.Tables(0).Rows.Count - 1)
                                                            Else
                                                                a = Assessment(AssessQuesKtr).PosAnswers.GetUpperBound(0) + 1
                                                                ReDim Preserve Assessment(AssessQuesKtr).PosAnswers(Assessment(AssessQuesKtr).PosAnswers.GetUpperBound(0) + ds_Asposanswr.Tables(0).Rows.Count)
                                                            End If
                                                            Dim aKtr As Integer
                                                            For aKtr = 0 To ds_Asposanswr.Tables(0).Rows.Count - 1
                                                                Assessment(AssessQuesKtr).PosAnswers(aKtr + a).AnswerText = ds_Asposanswr.Tables(0).Rows(aKtr)(0)
                                                                Assessment(AssessQuesKtr).PosAnswers(aKtr + a).AnswerKey = ds_Asposanswr.Tables(0).Rows(aKtr)(2)
                                                                Assessment(AssessQuesKtr).PosAnswers(aKtr + a).PointValue = ds_Asposanswr.Tables(0).Rows(aKtr)(1)
                                                                Assessment(AssessQuesKtr).PosAnswers(aKtr + a).QuestKey = Assessment(AssessQuesKtr).QuestKey
                                                            Next
                                                        End If
                                                        Assessment(AssessQuesKtr).Evaluate = ds_Assessments.Tables(0).Rows(0)(5) 'oAssessment.fields("evaluate").value
                                                        Assessment(AssessQuesKtr).Eval_Stren = ds_Assessments.Tables(0).Rows(0)(1) 'oAssessment.fields("eval_stren").value
                                                        Assessment(AssessQuesKtr).Eval_Need = ds_Assessments.Tables(0).Rows(0)(2) 'oAssessment.fields("eval_need").value
                                                    End If
                                                Else
                                                    Assessment(AssessQuesKtr).Evaluate = ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(5) 'oAssessQues.fields("evaluate").value
                                                    Assessment(AssessQuesKtr).Eval_Stren = ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(3) 'oAssessQues.fields("eval_stren").value
                                                    Assessment(AssessQuesKtr).Eval_Need = ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(4) 'oAssessQues.fields("eval_need").value
                                                End If
                                                ds_Asposanswr.Clear()
                                                ds_Asposanswr.Dispose()
                                                ds_Asposanswr = Nothing
                                                da_Asposanswr.Dispose()
                                                da_Asposanswr = Nothing
                                            End If
                                            GetsaNote = GetsaNote Or Assessment(AssessQuesKtr).Evaluate

                                            If ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(1) = "Multiple Choice" Then
                                                Assessment(AssessQuesKtr).QuestControl = "ComboBox"
                                            ElseIf ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(1) = "Text" Then
                                                GetsaNote = True
                                                Assessment(AssessQuesKtr).QuestControl = "EditBox"
                                            ElseIf ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(1) = "Narrative" Then
                                                GetsaNote = True
                                                Assessment(AssessQuesKtr).QuestControl = "EditBox"
                                            ElseIf ds_AssessQues.Tables(0).Rows(AssessQuesKtr)(1) = "Numeric" Then
                                                Assessment(AssessQuesKtr).QuestControl = "NumericUpDown"
                                            End If
                                            currquest = currquest + 1
                                            'With .pageframe1
                                            '    .page2.enabled = True
                                            '    .page3.enabled = True
                                            '    .page4.enabled = True
                                            'End With
                                        Next
                                        ds_AssessQues.Clear()
                                        ds_AssessQues.Dispose()
                                        ds_AssessQues = Nothing
                                        da_AssessQues.Dispose()
                                        da_AssessQues = Nothing
                                        Sections(SecKtr).EndRow = currquest - 1
                                    End If
                                Catch ex As Exception
                                End Try
                            Next
                            ds_AssessSection.Clear()
                            ds_AssessSection.Dispose()
                            ds_AssessSection = Nothing
                            da_AssessSection.Dispose()
                            da_AssessSection = Nothing
                        End If
                    Catch ex As Exception

                    End Try
                Else
                    ReDim Sections(0) '[1,9]
                    '* array colums Sectionkey, section number, startrow, endrow, section name, asection_key, cumulative score, cumulative possible score, reserved asection_key
                    Sections(0).SectionKey = 0
                    Sections(0).SectionNumber = 1
                    Sections(0).StartRow = 0
                    Sections(0).EndRow = 0
                    Sections(0).SectionName = ""
                    Sections(0).aSectionKey = 0
                    Sections(0).Score = 0
                    Sections(0).PossibleScore = 0
                    Sections(0).ReservedaSectionKey = 0
                End If
            Catch ex As Exception
                .GetsaNote = False
                '.QuesText(0) = ""
            End Try
            QuestCount = AssessQuesKtr
            SectionCount = thissect
        End With
    End Sub
    Private Sub SetupTabPage1()
        'Multiple Choice - 20 per page
        'Label     Location    combobox Location    size

        'Label1    7,7         Combo1   575,3       195,21
        'Label2    7,31        Combo2   575,27      195,21
        'Label3    7,55        Combo3   575,51      195,21
        'Label4    7,79        Combo4   575,75      195,21
        'Label5    7,103       Combo5   575,99      195,21
        'Label6    7,127       Combo6   575,123     195,21
        'Label7    7,151       Combo7   575,147     195,21
        'Label8    7,175       Combo8   575,171     195,21
        'Label9    7,199       Combo9   575,195     195,21
        'Label10   7,223       Combo10  575,219     195,21
        'Label11   7,247       Combo11  575,243     195,21
        'Label12   7,271       Combo12  575,267     195,21
        'Label13   7,295       Combo13  575,291     195,21
        'Label14   7,319       Combo14  575,315     195,21
        'Label15   7,343       Combo15  575,339     195,21
        'Label16   7,367       Combo16  575,363     195,21
        'Label17   7,391       Combo17  575,387     195,21
        'Label18   7,415       Combo18  575,411     195,21
        'Label19   7,439       Combo19  575,435     195,21
        'Label20   7,463       Combo20  575,459     195,21
        Dim ComboBoxHeight As Integer = 21
        Dim BoxSpacing As Integer = 3
        Dim EditBoxHeight As Integer = 56
        Dim MaxYforEditBox As Integer = 424
        Dim MaxYforComboBox As Integer = 459
        Dim BoxTop As Integer = 3
        Dim LabelTop As Integer = 7
        With AssessorForm
            If AssessQuesKtr > 0 Then
                'PageWorkingOn = 0
                'AddTabPage()
                Dim top As Integer = 10
                Dim CurrQues As Integer
                For CurrQues = 0 To AssessQuesKtr - 1
                    If Assessment(CurrQues).QuestControl = "ComboBox" Then
                        'If BoxTop + 24 > MaxYforComboBox Then
                        '    AddTabPage()
                        '    PageWorkingOn = PageWorkingOn + 1
                        '    BoxTop = 3
                        '    LabelTop = 7
                        'End If
                        Dim box As New ComboBox
                        box.Location = New System.Drawing.Point(465, top)
                        box.Size = New System.Drawing.Size(257, 21)
                        box.Name = "Combo" + CurrQues.ToString.Trim
                        Dim cQuesKey As Integer = Assessment(CurrQues).QuestKey
                        Dim a As Integer
                        For a = 0 To Assessment(CurrQues).PosAnswers.GetUpperBound(0)
                            If Assessment(CurrQues).PosAnswers(a).QuestKey = cQuesKey Then
                                box.Items.Add(Assessment(CurrQues).PosAnswers(a).AnswerText)
                            End If
                        Next
                        'box.Items.Add("yes")
                        .Panel1.Controls.Add(box)
                        Dim lbl As New Label
                        lbl.Location = New System.Drawing.Point(15, top)
                        lbl.Size = New System.Drawing.Size(434, 19)
                        lbl.AutoSize = False
                        lbl.Text = Assessment(CurrQues).QuesText
                        .Panel1.Controls.Add(lbl)
                        'AddLabel(BoxTop + 4, .QuesText(CurrQues))
                        'AddCombo(BoxTop)
                        'BoxTop = BoxTop + ComboBoxHeight + BoxSpacing
                        top = top + box.Height + BoxSpacing
                    ElseIf Assessment(CurrQues).QuestControl = "EditBox" Then
                        'If BoxTop + 59 > MaxYforEditBox Then
                        '    AddTabPage()
                        '    PageWorkingOn = PageWorkingOn + 1
                        '    BoxTop = 3
                        '    LabelTop = 7
                        'End If
                        Dim box As New TextBox
                        box.Location = New System.Drawing.Point(465, top)
                        box.Size = New System.Drawing.Size(257, 69)
                        box.ScrollBars = ScrollBars.Vertical
                        box.Name = "Edit" + CurrQues.ToString.Trim
                        .Panel1.Controls.Add(box)
                        Dim lbl As New Label
                        lbl.Location = New System.Drawing.Point(15, top)
                        lbl.Size = New System.Drawing.Size(434, 19)
                        lbl.AutoSize = False
                        lbl.Text = Assessment(CurrQues).QuesText
                        'AddLabel(BoxTop + 4, .QuesText(CurrQues))
                        'AddEdit(BoxTop)
                        'BoxTop = BoxTop + EditBoxHeight + BoxSpacing
                        top = top + box.Height + BoxSpacing
                    ElseIf Assessment(CurrQues).QuestControl = "NumericUpDown" Then
                        Dim box As New NumericUpDown
                        box.Location = New System.Drawing.Point(671, top)
                        box.Size = New System.Drawing.Size(51, 20)
                        box.Name = "Num" + CurrQues.ToString.Trim
                        .Panel1.Controls.Add(box)
                        Dim lbl As New Label
                        lbl.Location = New System.Drawing.Point(15, top)
                        lbl.Size = New System.Drawing.Size(434, 19)
                        lbl.AutoSize = False
                        lbl.Text = Assessment(CurrQues).QuesText
                        top = top + box.Height + BoxSpacing
                    End If
                Next
            End If
            '        'why do this?
            '        'declare .evaluate[.questcount]
            '        'declare .eval_stren[.questcount]
            '        'declare .eval_need[.questcount]
            '        'declare .numericanswer[.questcount]
            '        'declare .textanswer[.questcount]
            '        'declare .beforenumeric_answer[.questcount]
            '        'declare .beforetext_answer[.questcount]
            '        'declare .answerkey[.questcount]
            '        NumericAnswer = 0
            '        TextAnswer = ""
            '        AnswerKey = 0
            '        ReDim prompts(AssessQuesKtr)
            '        Dim worktop As Integer = .HTextBox6.Font.Size * 0.875
            '        Dim workpage As TabPage = .TabControl1.TabPages(0) '.pageframe1.pages(1)
            '        Dim workpage2 As String = "me.TabControl1.TabPages(0)" '"me.pageframe1.pages()"
            '        Dim AnswerScoreCols As Integer = 2
            '        ReDim AnswerScores(Math.Max(1, QuestCount), AnswerScoreCols)
            '        ReDim MaxScore(QuestCount)
            '        Dim z As Integer
            '        For z = 0 To QuestCount
            '            AnswerScores(z, 0) = 0
            '            AnswerScores(z, 1) = 0
            '        Next
            '        Dim LineSize, NeedLines As Integer
            '        For z = 0 To QuestCount
            '            MaxScore(z) = 0
            '            LineSize = .HTextBox6.Font.Size * 1.75
            '            If VarType(QuestControl(z)) = "L" Then
            '                NeedLines = 4.25
            '            ElseIf QuestControl(z) = "ComboBox" Then
            '                NeedLines = 4.25
            '            ElseIf .QuestControl(z) = "EditBox" Then
            '                NeedLines = 9.5
            '            Else
            '                NeedLines = 4.25
            '            End If
            '            'If worktop > .pageframe1.height - (LineSize * NeedLines) Then
            '            If worktop > .TabControl1.Height - (LineSize * NeedLines) Then
            '                .TabControl1.TabPages.Add(New System.Windows.Forms.TabPage) '.pageframe1.pagecount = .pageframe1.pagecount + 1
            '                workpage = .TabControl1.TabPages(.TabControl1.TabPages.Count - 1) '.pageframe1.pages(.pageframe1.pagecount)
            '                workpage2 = "me.TabControl1.TabPages(" + (Me.TabControl1.TabPages.Count - 1).ToString.Trim + ")" 'LTrim(Str(.pageframe1.pagecount)) + ")"
            '                Dim page As System.Windows.Forms.TabPage
            '                For Each page In Me.TabControl1.TabPages
            '                    If page.TabIndex > 0 Then
            '                        page.TabIndex = page.TabIndex + 1
            '                    End If
            '                Next
            '                workpage.TabIndex = 1
            '                '.pageorder = .pageframe1.pagecount - 3
            '                'workpage.FontSize = .FontSize
            '                'workpage.Caption = "Page" + LTrim(Str(.pageframe1.pagecount - 3))
            '                'worktop = .FontSize * 0.875
            '            End If
            '            ret = workpage.addobject("Label" + LTrim(Str(z)), "Label")
            '            prompts(z) = eval(workpage2 + "." + "Label" + LTrim(Str(z)))
            '            prompts(z).FontSize = .FontSize
            '            prompts(z).Height = (.FontSize * 1.75)
            '            prompts(z).Left = .pageframe1.width * 0.02
            '            prompts(z).caption = .QuesText(z)
            '            prompts(z).Top = worktop
            '            prompts(z).Visible = True
            '            If VarType(.QuestControl(z)) = "L" Then
            '            ElseIf "" = .QuestControl(z) Then
            '            ElseIf .QuestControl(z) = "ComboBox" Then
            '                ret = workpage.addobject("Answer" + LTrim(Str(z)), "AssessCombo")
            '                .QuestControl(z) = eval(workpage2 + "." + "Answer" + LTrim(Str(z)))
            '            ElseIf .QuestControl(z) = "TextBox" Then
            '                ret = workpage.addobject("Answer" + LTrim(Str(z)), "AssessText")
            '                .QuestControl(z) = eval(workpage2 + "." + "Answer" + LTrim(Str(z)))
            '            ElseIf .QuestControl(z) = "EditBox" Then
            '                ret = workpage.addobject("Answer" + LTrim(Str(z)), "AssessEdit")
            '                .QuestControl(z) = eval(workpage2 + "." + "Answer" + LTrim(Str(z)))
            '            Else
            '                ret = workpage.addobject("Answer" + LTrim(Str(z)), .QuestControl(z))
            '                .QuestControl(z) = eval(workpage2 + "." + "Answer" + LTrim(Str(z)))
            '            End If
            '            If fromtodo Then
            '                holdin = ToDoForm.holdinganswers And ToDoForm.heldassesskey = Me.Assessment_Key
            '                ParentForm = ToDoForm
            '            Else
            '                holdin = mpfform.holdinganswers And mpfform.heldassesskey = Me.Assessment_Key
            '                ParentForm = mpfform
            '            End If
            '            If holdin Then
            '                NumericAnswer(z) = ParentForm.heldnumericanswers(z)
            '                TextAnswer(z) = ParentForm.heldtextanswers(z)
            '            Else
            '                tq = "select numeric_answer, text_answer from assessment_answers where quest_key=" + QuestKey(z).ToString.Trim
            '                Try
            '                    Stuff_Cmd.CommandText = tq
            '                    da_Stuff.SelectCommand = Stuff_Cmd
            '                    da_Stuff.Fill(ds_Stuff, "assessment_answers")
            '                Catch ex As Exception

            '                End Try
            '                If ds_Stuff.Tables("assessment_answers").Rows.Count > 0 Then 'Not oAsmanswr.eof Then
            '                    NumericAnswer(z) = ds_Stuff.Tables("assessment_answers").Rows(0)(0) 'oAsmanswr.fields("numeric_answer").value)
            '                    TextAnswer(z) = ds_Stuff.Tables("assessment_answers").Rows(0)(1) 'oAsmanswr.fields("text_answer").value)
            '                End If
            '            End If
            '            'ParentForm = ""
            '            'release(ParentForm)
            '            If VarType(.QuestControl(z)) <> "O" Then
            '            ElseIf lower(.QuestControl(z).class) = "assesscombo" Then
            '                prompts(z).Width = .pageframe1.width * 0.7
            '                QuestControl(z).FontSize = .FontSize
            '                QuestControl(z).Height = (.FontSize * 2.4)
            '                QuestControl(z).width = .pageframe1.width * 0.24
            '                QuestControl(z).left = .pageframe1.width * 0.74
            '                QuestControl(z).top = worktop + (.FontSize * 0.25)
            '                QuestControl(z).style = 2
            '                tq = "select answertext,pointvalue from asposanswr where quest_key=" + QuestKey(z).ToString.Trim + " order by sequence"
            '                Try
            '                    Stuff_Cmd.CommandText = tq
            '                    da_Stuff.SelectCommand = Stuff_Cmd
            '                    da_Stuff.Fill(ds_Stuff, "asposanswr3")
            '                Catch ex As Exception

            '                End Try
            '                If Not ds_Stuff.Tables("asposanswr3").Rows.Count > 0 Then 'oAsposanswr.eof Then
            '                    tq = "select answertext,pointvalue from asposanswr where section_key=" + QuestSectKey(z).ToString.Trim + " order by sequence"
            '                    Try
            '                        Stuff_Cmd.CommandText = tq
            '                        da_Stuff.SelectCommand = Stuff_Cmd
            '                        da_Stuff.Fill(ds_Stuff, "asposanswr4")
            '                    Catch ex As Exception

            '                    End Try
            '                    If Not ds_Stuff.Tables("asposanswr4").Rows.Count > 0 Then 'oAsposanswr.eof Then
            '                        tq = "select answertext,pointvalue from asposanswr where assessment_key=" + Assessment_Key.ToString.Trim + " order by sequence"
            '                        Try
            '                            Stuff_Cmd.CommandText = tq
            '                            da_Stuff.SelectCommand = Stuff_Cmd
            '                            da_Stuff.Fill(ds_Stuff, "asposanswr5")
            '                        Catch ex As Exception

            '                        End Try
            '                    End If
            '                End If
            '                anscount = 0

            '                Dim k As Integer
            '                If ds_Stuff.Tables("asposanswr3").Rows.Count > 0 Then
            '                    ReDim AnswerScores(QuestCount, ds_Stuff.Tables("asposanswer3").Rows.Count - 1)
            '                    ReDim questanswer(QuestCount, ds_Stuff.Tables("asposanswer3").Rows.Count - 1)
            '                    For k = 0 To ds_Stuff.Tables("asposanswer3").Rows.Count - 1 'Do While Not oAsposanswr.eof
            '                        anscount = anscount + 1
            '                        QuestControl(z).AddItem(ds_stuff.Tables("asposanswer3").Rows(k)(0)'oAsposanswr.fields("answertext").value))
            '                        If anscount > AnswerScoreCols Then
            '                            For zcol = AnswerScoreCols To anscount
            '                                For zrow = 1 To .QuestCount
            '                                    AnswerScores(zrow, zcol) = 0
            '                                    questanswer(zrow, zcol) = 0
            '                                Next
            '                            Next
            '                            AnswerScoreCols = anscount
            '                        End If
            '                        AnswerScores(z, anscount) = ds_Stuff.Tables("asposanswer3").Rows(k)(1) ' oAsposanswr.fields("pointvalue").value
            '                        questanswer(z, anscount) = ds_Stuff.Tables("asposanswer3").Rows(k)(0) 'oAsposanswr.fields("answertext").value
            '                        MaxScore(z) = Math.Max(MaxScore(z), ds_Stuff.Tables("asposanswer3").Rows(k)(1))
            '                    Next
            '                ElseIf ds_Stuff.Tables("asposanswr4").Rows.Count > 0 Then
            '                    ReDim AnswerScores(QuestCount, ds_Stuff.Tables("asposanswer4").Rows.Count - 1)
            '                    ReDim questanswer(QuestCount, ds_Stuff.Tables("asposanswer4").Rows.Count - 1)
            '                    For k = 0 To ds_Stuff.Tables("asposanswer4").Rows.Count - 1 'Do While Not oAsposanswr.eof
            '                        anscount = anscount + 1
            '                        QuestControl(z).AddItem(ds_stuff.Tables("asposanswer4").Rows(k)(0)'oAsposanswr.fields("answertext").value))
            '                        If anscount > AnswerScoreCols Then
            '                            For zcol = AnswerScoreCols To anscount
            '                                For zrow = 1 To .QuestCount
            '                                    AnswerScores(zrow, zcol) = 0
            '                                    questanswer(zrow, zcol) = 0
            '                                Next
            '                            Next
            '                            AnswerScoreCols = anscount
            '                        End If
            '                        AnswerScores(z, anscount) = ds_Stuff.Tables("asposanswer4").Rows(k)(1) ' oAsposanswr.fields("pointvalue").value
            '                        questanswer(z, anscount) = ds_Stuff.Tables("asposanswer4").Rows(k)(0) 'oAsposanswr.fields("answertext").value
            '                        MaxScore(z) = Math.Max(MaxScore(z), ds_Stuff.Tables("asposanswer4").Rows(k)(1))
            '                    Next
            '                ElseIf ds_Stuff.Tables("asposanswr5").Rows.Count > 0 Then
            '                    ReDim AnswerScores(QuestCount, ds_Stuff.Tables("asposanswer5").Rows.Count - 1)
            '                    ReDim questanswer(QuestCount, ds_Stuff.Tables("asposanswer5").Rows.Count - 1)
            '                    For k = 0 To ds_Stuff.Tables("asposanswer5").Rows.Count - 1 'Do While Not oAsposanswr.eof
            '                        anscount = anscount + 1
            '                        QuestControl(z).AddItem(ds_stuff.Tables("asposanswer5").Rows(k)(0)'oAsposanswr.fields("answertext").value))
            '                        If anscount > AnswerScoreCols Then
            '                            For zcol = AnswerScoreCols To anscount
            '                                For zrow = 1 To .QuestCount
            '                                    AnswerScores(zrow, zcol) = 0
            '                                    questanswer(zrow, zcol) = 0
            '                                Next
            '                            Next
            '                            AnswerScoreCols = anscount
            '                        End If
            '                        AnswerScores(z, anscount) = ds_Stuff.Tables("asposanswer5").Rows(k)(1) ' oAsposanswr.fields("pointvalue").value
            '                        questanswer(z, anscount) = ds_Stuff.Tables("asposanswer5").Rows(k)(0) 'oAsposanswr.fields("answertext").value
            '                        MaxScore(z) = Math.Max(MaxScore(z), ds_Stuff.Tables("asposanswer5").Rows(k)(1))
            '                    Next
            '                End If
            '                QuestControl(z).sethotkeys()
            '                QuestControl(z).controlsource = "me.numericanswer[" + LTrim(Str(z)) + "]"
            '                QuestControl(z).visible = True
            '                worktop = worktop + (prompts(z).Height * 1.75)
            '            ElseIf QuestControl(z).class.tolower = "textbox" Or QuestControl(z).class.tolower = "assesstext" Then
            '                prompts(z).Width = .pageframe1.width * 0.7
            '                QuestControl(z).FontSize = .FontSize
            '                QuestControl(z).Height = (.FontSize * 2.75)
            '                QuestControl(z).width = .pageframe1.width * 0.24
            '                QuestControl(z).left = .pageframe1.width * 0.74
            '                QuestControl(z).top = worktop + (.FontSize * 0.25)
            '                QuestControl(z).InputMask = "9999999999.9999"
            '                QuestControl(z).controlsource = "me.numericanswer[" + LTrim(Str(z)) + "]"
            '                QuestControl(z).visible = True
            '                worktop = worktop + (prompts(z).Height * 2.75)
            '            ElseIf QuestControl(z).class.tolower = "editbox" Or QuestControl(z).class.tolower = "assessedit" Then
            '                prompts(z).Width = .pageframe1.width * 0.96
            '                QuestControl(z).FontSize = .FontSize
            '                QuestControl(z).Height = (.FontSize * 9)
            '                QuestControl(z).width = .pageframe1.width * 0.96
            '                QuestControl(z).left = .pageframe1.width * 0.02
            '                QuestControl(z).top = worktop + (.FontSize * 2)
            '                QuestControl(z).controlsource = "me.textanswer[" + LTrim(Str(z)) + "]"
            '                QuestControl(z).visible = True
            '                worktop = worktop + (prompts(z).Height * 7)
            '            End If
            '        Next
            '    End If
            '    local(thissect2, zsct2)
            '    thissect2 = 0
            '    insert_assessments_done = Asmdone_Key = 0
            '    If Asmdone_Key > 0 And Not ds_Stuff.Tables("assessment").Rows.Count = 0 Then 'oAssessment.eof Then
            '        tq = "select ddate,score,asmdone_key from assessments_done where asmdone_key=" + Asmdone_Key.ToString.Trim
            '        Try
            '            Stuff_Cmd.CommandText = tq
            '            da_Stuff.SelectCommand = Stuff_Cmd
            '            da_Stuff.Fill(ds_Stuff, "asmdone")
            '        Catch ex As Exception

            '        End Try
            '        insert_assessments_done = ds_Stuff.Tables("asmdone").Rows.Count = 0 'oAsmDone.eof
            '        If ds_Stuff.Tables("asmdone").Rows.Count > 0 Then
            '            Dim asmdoneKtr As Integer
            '            Dim da_AsmDoneSection As New OdbcDataAdapter
            '            Dim ds_AsmDoneSection As New DataSet
            '            For asmdoneKtr = 0 To ds_Stuff.Tables("asmdone").Rows.Count - 1 'Do While Not oAsmDone.eof
            '                tq = "select asection_key,sectioname,section_key,notes from assessment_section_done where asmdone_key=" + ds_Stuff.Tables("asmdone").Rows(asmdoneKtr)(2).ToString.Trim
            '                Try
            '                    Stuff_Cmd.CommandText = tq
            '                    da_AsmDoneSection.SelectCommand = Stuff_Cmd
            '                    da_AsmDoneSection.Fill(ds_AsmDoneSection, "asmdonesection")
            '                Catch ex As Exception
            '                End Try
            '                If ds_AsmDoneSection.Tables(0).Rows.Count > 0 Then
            '                    Dim da_AsmAnswer As New OdbcDataAdapter
            '                    Dim ds_AsmAnswer As New DataSet
            '                    Dim AsmDoneSectionKtr As Integer
            '                    For AsmDoneSectionKtr = 0 To ds_AsmDoneSection.Tables(0).Rows.Count - 1 'Do While Not oAsmDoneSection.eof
            '                        thissect2 = 0
            '                        For zsct2 = 0 To SectionCount
            '                            If Sections(zsct2).SectionKey = ds_AsmDoneSection.Tables(0).Rows(AsmDoneSectionKtr)(0) Then '.fields("section_key").value
            '                                thissect2 = zsct2
            '                            End If
            '                        Next
            '                        If thissect2 > 0 Then
            '                            Sections(thissect2).aSectionKey = ds_AsmDoneSection.Tables(0).Rows(AsmDoneSectionKtr)(0) '.fields("asection_key").value
            '                        End If
            '                        tq = "select numeric_answer,text_answer,quest_key,asmanswer_key from assessment_answers where asection_key=" + ds_AsmDoneSection.Tables(0).Rows(AsmDoneSection)(0).tostring.trim '.fields("asection_key").value))
            '                        Try
            '                            Stuff_Cmd.CommandText = tq
            '                            da_AsmAnswer.SelectCommand = Stuff_Cmd
            '                            da_AsmAnswer.Fill(ds_AsmAnswer, "AsmAnswer")
            '                        Catch ex As Exception
            '                        End Try
            '                        If ds_AsmAnswer.Tables(0).Rows.Count > 0 Then
            '                            Dim AsmAnswerKtr As Integer
            '                            For AsmAnswerKtr = 0 To ds_AsmAnswer.Tables(0).Rows.Count - 1 'Do While Not oAsmAnswer.eof
            '                                Dim QuestAt As Integer
            '                                Dim QuestFound As Boolean = False
            '                                For QuestAt = 0 To QuestKey.GetUpperBound(0)
            '                                    If ds_AsmAnswer.Tables(0).Rows(AsmAnswerKtr)(2) = QuestKey(QuestAt) Then
            '                                        QuestFound = True
            '                                        Exit For
            '                                    End If
            '                                Next
            '                                'questat = ascan(.QuestKey, oAsmAnswer.fields("quest_key").value)
            '                                If QuestFound Then 'If questat > 0 Then
            '                                    NumericAnswer(QuestAt) = ds_AsmAnswer.Tables(0).Rows(AsmAnswerKtr)(0) '.fields("numeric_answer").value)
            '                                    TextAnswer(QuestAt) = ds_AsmAnswer.Tables(0).Rows(AsmAnswerKtr)(1) 'oAsmAnswer.fields("text_answer").value)
            '                                    AnswerKey(QuestAt) = ds_AsmAnswer.Tables(0).Rows(AsmAnswerKtr)(3) 'oAsmAnswer.fields("asmanswer_key").value)
            '                                End If
            '                            Next
            '                        End If
            '                        ds_AsmAnswer.Clear()
            '                    Next
            '                End If
            '                ds_AsmDoneSection.Clear()
            '            Next
            '        End If
            '    End If
            '    For zsct = 0 To SectionCount
            '        If Sections(zsct).aSectionKey = 0 Then
            '            .Sections(zsct).ReservedaSectionKey = GetaKey("ASSESSMENT_SECTION_DONE")
            '        End If
            '    Next
            '    If Asmdone_Key = 0 Then
            '        asmdone_key2 = GetaKey("ASSESSMENTS_DONE")
            '        If fromtodo Then
            '            MsgBox("fix stuff from todolist", MsgBoxStyle.OkOnly)
            '            'todoform.pageframe1.page1.gsel1.dataray[max(1,todoform.pageframe1.page1.gsel1.list.listindex),20]=.asmdone_key2
            '        Else
            '        mpfform.gsel2.dataray[max(1,mpfform.gsel2.list.listindex),15]=.asmdone_key2
            '        End If
            '    Else
            '        .asmdone_key2 = .Asmdone_Key
            '    End If
            '    '* end sample data


            '    Stuff_Connection.Close()

            '    Dim a As Integer
            '    'acopy(.numericanswer, .beforenumeric_answer)
            '    ReDim BeforeNumeric_Answer(NumericAnswer.GetUpperBound(0))
            '    For a = 0 To NumericAnswer.GetUpperBound(0)
            '        BeforeNumeric_Answer(a) = NumericAnswer(a)
            '    Next
            '    'acopy(.textanswer, .beforetext_answer)
            '    ReDim BeforeText_Answer(TextAnswer.GetUpperBound(0))
            '    For a = 0 To TextAnswer.GetUpperBound(0)
            '        BeforeText_Answer(a) = TextAnswer(a)
            '    Next
            '    If QuestCount > 0 Then
            '        QuestControl(1).setfocus()
            '    End If
            'End With
            ''With Me.pageframe1.page2.gsel1
            ''    .foreignkeycount = 3
            ''  dimension .foreignkeyname[3]
            ''  dimension .foreignkeyvalue[3]
            ''  .foreignkeyname[1]="ASECTION_KEY"
            ''  .foreignkeyname[2]="CLIENT_KEY"
            ''  .foreignkeyname[3]="STAFF_KEY"
            ''  if me.sections[1,6]=0
            ''    .foreignkeyvalue[1]=me.sections[1,9]
            ''    Else
            ''    .foreignkeyvalue[1]=me.sections[1,6]
            ''    End If
            ''  .foreignkeyvalue[2]=openclikey
            ''  .foreignkeyvalue[3]=userstafky
            ''End With
            ''              With .pageframe1.page3.gsel1
            ''                  .foreignkeycount = 3
            ''  dimension .foreignkeyname[3]
            ''  dimension .foreignkeyvalue[3]
            ''  .foreignkeyname[1]="ASECTION_KEY"
            ''  .foreignkeyname[2]="CLIENT_KEY"
            ''  .foreignkeyname[3]="STAFF_KEY"
            ''  if me.sections[1,6]=0
            ''    .foreignkeyvalue[1]=me.sections[1,9]
            ''                  Else
            ''    .foreignkeyvalue[1]=me.sections[1,6]
            ''                  End If
            ''  .foreignkeyvalue[2]=openclikey
            ''  .foreignkeyvalue[3]=userstafky
            ''                  endwith()
            ''                  With .pageframe1.page4.gsel1
            ''                      .foreignkeycount = 3
            ''  dimension .foreignkeyname[3]
            ''  dimension .foreignkeyvalue[3]
            ''  .foreignkeyname[1]="ASECTION_KEY"
            ''  .foreignkeyname[2]="CLIENT_KEY"
            ''  .foreignkeyname[3]="STAFF_KEY"
            ''  if me.sections[1,6]=0
            ''    .foreignkeyvalue[1]=me.sections[1,9]
            ''                      Else
            ''    .foreignkeyvalue[1]=me.sections[1,6]
            ''                      End If
            ''  .foreignkeyvalue[2]=openclikey
            ''  .foreignkeyvalue[3]=userstafky
            ''  recommenderkeyelem=ascan(allstaff,.dataray[max(1,.list.listindex),10])
            ''                      If recommenderkeyelem > 0 And .rowcount > 0 Then
            ''                          Me.pageframe1.page4.Combo1.listindex = asubscript(allStaff, recommenderkeyelem, 1)
            ''                      Else
            ''                          Me.pageframe1.page4.Combo1.listindex = 0
            ''                      End If
            ''  discipkeyelem=ascan(alldisc,trim(.dataray[max(1,.list.listindex),6]))
            ''                      Me.pageframe1.page4.Pickfly1.listindex = discipkeyelem
            ''                      '	    for z=1 to .rowcount
            ''                      '	      do case
            ''                      '	      case .dataray[z,11]>0
            ''                      '	        .dataray[z,3]="Training"
            ''                      '	      case .dataray[z,12]>0
            ''                      '	        .dataray[z,3]="Service"
            ''                      '	      endcase
            ''                      '	    next
            ''  do case
            ''  case lower(trim(.dataray[max(1,.list.listindex),3]))$lower(refertotrain)
            ''                          .textbox4.rowsource = "objchoice"
            ''  case lower(trim(.dataray[max(1,.list.listindex),3]))$lower(refertoserv)
            ''                          .textbox4.rowsource = "servobjchoice"
            ''  case trim(.dataray[max(1,.list.listindex),3])="Assistive Device"
            ''                          .textbox4.rowsource = "assisdevchoice"
            ''                          otherwise()
            ''                          .textbox4.rowsource = ""
            ''                          endcase()
            ''                          .list.refresh()
            ''                          endwith()
            ''                          endwith()
            ''                          With Me.pageframe1.page4.gsel1
            ''                              If .list.ListIndex = 0 And .rowcount > 0 Then
            ''                                  .list.ListIndex = 1
            ''                              End If
            ''if .list.ListIndex>0 and  (not  ""=.dataray[.list.listindex,1])
            ''                                  .boptions.enabled = True
            ''                              Else
            ''                                  .boptions.enabled = False
            ''                              End If
            ''                              .boptions.refresh()
        End With
    End Sub

    'Private Sub AddTabPage()
    '    Dim PagesToKeep() As Object
    '    Dim z As Integer
    '    If PagesAdded = 0 Then
    '        TabControl1.TabPages.Clear()
    '        PagesAdded = PagesAdded + 1
    '        TabControl1.TabPages.Add(BlankTabPage)
    '        For z = 0 To 2
    '            TabControl1.TabPages.Add(AlwaysHavePages(z))
    '        Next
    '    Else
    '        ReDim PagesToKeep(PagesAdded - 1)
    '        For z = 0 To PagesAdded - 1
    '            PagesToKeep(z) = TabControl1.TabPages(z)
    '        Next
    '        TabControl1.TabPages.Clear()
    '        For z = 0 To PagesAdded - 1
    '            TabControl1.TabPages.Add(PagesToKeep(z))
    '        Next
    '        PagesAdded = PagesAdded + 1
    '        TabControl1.TabPages.Add(BlankTabPage)
    '        For z = 0 To 2
    '            TabControl1.TabPages.Add(AlwaysHavePages(z))
    '        Next
    '    End If
    'End Sub
    'Private Sub AddLabel(ByRef Top As Integer, ByRef Txt As String)
    '    Dim box As New Label
    '    'Specify the location and the size
    '    box.Location = New System.Drawing.Point(7, Top)
    '    box.Text = Txt
    '    'Add it to the forms control collection
    '    TabControl1.TabPages(PageWorkingOn).Controls.Add(box)
    '    Me.Refresh()
    'End Sub
    'Private Sub AddCombo(ByRef Top As Integer)
    '    Dim box As New ComboBox
    '    'Specify the location and the size
    '    box.Location = New System.Drawing.Point(575, Top)
    '    box.Size = New System.Drawing.Size(195, 21)
    '    'box.Items.Add("Page " + TabControl1.SelectedIndex.ToString.Trim + "Item 1")
    '    'box.Items.Add("Page " + TabControl1.SelectedIndex.ToString.Trim + "Item 2")
    '    'box.Items.Add("Page " + TabControl1.SelectedIndex.ToString.Trim + "Item 3")
    '    'Add it to the forms control collection
    '    TabControl1.TabPages(PageWorkingOn).Controls.Add(box)
    '    AssessControlCount = AssessControlCount + 1
    '    ReDim Preserve AssessControls(AssessControlCount - 1)
    '    AssessControls(AssessControlCount - 1) = box
    '    Me.Refresh()

    'End Sub
    'Private Sub AddEdit(ByRef Top As Integer)
    '    Dim box As New TextBox
    '    'Specify the location and the size
    '    box.Location = New System.Drawing.Point(575, Top)
    '    box.Multiline = True
    '    box.Size = New System.Drawing.Size(195, 56)
    '    box.ScrollBars = ScrollBars.Vertical
    '    'Add it to the forms control collection
    '    TabControl1.TabPages(TabControl1.SelectedIndex).Controls.Add(box)
    '    AssessControlCount = AssessControlCount + 1
    '    ReDim Preserve AssessControls(AssessControlCount - 1)
    '    AssessControls(AssessControlCount - 1) = box
    '    Me.Refresh()
    'End Sub
    Public AssessControlCount As Integer
    Public AssessControls() As Object
    Friend Sub ActionOnTabPage2_Enter(ByVal sender As Object, ByVal e As System.EventArgs)
        'Dim ctrl As Control
        'For Each ctrl In Me.Panel1.Controls
        '    If ctrl.GetType.Name = "Label" Then
        '    ElseIf ctrl.GetType.Name = "ComboBox" Then
        '        If ctrl.Text = "" Then '.selectedindex < 0 Then
        '            Me.TabPage1.BringToFront()
        '            ctrl.Focus()
        '            Exit Sub
        '        End If
        '    Else
        '        MsgBox("Check control type here")
        '    End If
        'Next

    End Sub 'ActionOnTabPage2_Enter

    Friend Sub ActionOnTabPage1_Leave(ByVal sender As Object, ByVal e As System.EventArgs)

        Dim ctrl As Control
        AllowSteNeed = True

        With AssessorForm
            For Each ctrl In .Panel1.Controls
                If ctrl.GetType.Name = "Label" Then
                ElseIf ctrl.GetType.Name = "ComboBox" Then
                    If ctrl.Text = "" Then '.selectedindex < 0 Then
                        '.TabPage1.BringToFront()
                        'ctrl.Focus()
                        MsgBox("The PPS cannot calculate Strengths and Needs at this time as not all of the Assessment's questions have been answered.", MsgBoxStyle.Information + MsgBoxStyle.OkOnly, "Assessment Incomplete")
                        AllowSteNeed = False
                        .g1_Insert.Enabled = False
                        .g1_Edit.Enabled = False
                        .g1_Delete.Enabled = False
                        .g2_Insert.Enabled = False
                        .g2_Edit.Enabled = False
                        .g2_Delete.Enabled = False
                        Exit Sub
                    End If
                Else
                    MsgBox("Check control type here")
                End If
            Next
            Dim CtrlNum, AnsNum As Integer
            ReDim NewAnswers(Assessment.GetUpperBound(0))
            For Each ctrl In .Panel1.Controls
                If ctrl.Name.IndexOf("Combo") >= 0 Then
                    CtrlNum = Int(ctrl.Name.Substring(5, ctrl.Name.Length - 5))
                    Assessment(CtrlNum).QuestTextAnswer = ctrl.Text.Trim
                    For AnsNum = 0 To Assessment(CtrlNum).PosAnswers.GetUpperBound(0)
                        If ctrl.Text.Trim = Assessment(CtrlNum).PosAnswers(AnsNum).AnswerText.Trim Then
                            Assessment(CtrlNum).QuestNumericAnswer = Assessment(CtrlNum).PosAnswers(AnsNum).PointValue
                            Exit For
                        End If
                    Next
                    NewAnswers(CtrlNum).TextAnswer = ctrl.Text.Trim
                ElseIf ctrl.Name.IndexOf("Edit") >= 0 Then
                    CtrlNum = Int(ctrl.Name.Substring(4, ctrl.Name.Length - 4))
                    Assessment(CtrlNum).QuestTextAnswer = ctrl.Text.Trim
                    NewAnswers(CtrlNum).TextAnswer = ctrl.Text.Trim
                ElseIf ctrl.Name.IndexOf("Num") >= 0 Then
                    CtrlNum = Int(ctrl.Name.Substring(3, ctrl.Name.Length - 3))
                    Assessment(CtrlNum).QuestNumericAnswer = Int(ctrl.Text)
                    NewAnswers(CtrlNum).NumericAnswer = Int(ctrl.Text)
                End If
            Next
            .g1_Insert.Enabled = permitted("Strengths", "Insert")
            .g1_Edit.Enabled = permitted("Strengths", "Update")
            .g1_Delete.Enabled = permitted("Strengths", "Delete")
            .g2_Insert.Enabled = permitted("Strengths", "Insert")
            .g2_Edit.Enabled = permitted("Strengths", "Update")
            .g2_Delete.Enabled = permitted("Strengths", "Delete")

        End With 'AssessorForm
    End Sub 'ActionOnTabPage1_Leave

    Public Sub StreNeed()
        Dim StrenRows(Me.StrenNum)
        Dim StrenLen As Integer = 0
        Dim NeedRows(Me.NeedNum)
        Dim NeedLen As Integer = 0
        Dim CalcStreNeed As Boolean = False
        Dim z, y, MyScore As Integer
        If FirstTimeThru Then
            CalcStreNeed = True
        Else
            For z = 0 To OriginalAnswers.GetUpperBound(0)
                If OriginalAnswers(z).TextAnswer.Trim <> NewAnswers(z).TextAnswer.Trim Then
                    CalcStreNeed = True
                    Exit For
                End If
            Next
            If Not CalcStreNeed Then
                For z = 0 To OriginalAnswers.GetUpperBound(0)
                    If OriginalAnswers(z).NumericAnswer <> NewAnswers(z).NumericAnswer Then
                        CalcStreNeed = True
                        Exit For
                    End If
                Next
            End If
        End If
        If FirstTimeThru Or CalcStreNeed Then
            If Not FirstTimeThru Then
                Dim UserSaid As MsgBoxResult
                UserSaid = MsgBox("Some answers have changed which may change the Strengths and Needs.  Do you want to recalculate?", MsgBoxStyle.Exclamation + MsgBoxStyle.YesNo)
                If UserSaid = MsgBoxResult.Yes Then
                    CalcStreNeed = True
                Else
                    CalcStreNeed = False
                End If
            Else
                CalcStreNeed = True
            End If
            If CalcStreNeed Then
                If Not FirstTimeThru Then
                    Dim tq As String
                    For z = 0 To ds_Strengths.Tables(0).Rows.Count - 1
                        tq = "delete strengths where strength_key=" + ds_Strengths.Tables(0).Rows(z)(ds_Strengths.Tables(0).Columns.Count - 1)
                        Strengths_Cmd.CommandText = tq
                        Try
                            Strengths_Cmd.ExecuteNonQuery()
                        Catch ex2 As Exception
                        End Try
                    Next
                    ds_Strengths.Clear()
                    For z = 0 To ds_Needs.Tables(0).Rows.Count - 1
                        tq = "delete needs where need_key=" + ds_Needs.Tables(0).Rows(z)(ds_Needs.Tables(0).Columns.Count - 1)
                        Needs_Cmd.CommandText = tq
                        Try
                            Needs_Cmd.ExecuteNonQuery()
                        Catch ex As Exception
                        End Try
                    Next
                    ds_Needs.Clear()
                    With Me
                        Dim ctrl As Control
                        z = 0
                        For Each ctrl In AssessorForm.Panel1.Controls
                            If ctrl.GetType.Name <> "Label" Then
                                If Assessment(z).Evaluate And ctrl.GetType.Name = "TextBox" Then
                                    GetsEval = True
                                    UsingAnswerScores = False

                                End If
                            End If

                        Next
                    End With
                    For z = 0 To AssessQuesKtr
                        If Assessment(z).Evaluate And Assessment(z).QuestControl.ToLower <> "editbox" Then
                            GetsEval = True
                            UsingAnswerScores = False
                            For y = 0 To Assessment(z).PosAnswers.GetUpperBound(0) 'Alen(.AnswerScores, 2)
                                If Assessment(z).PosAnswers(y).PointValue > 0 Then ' .answerscores[z,y]>0
                                    UsingAnswerScores = True
                                    Exit For
                                End If
                            Next
                            If UsingAnswerScores Then
                                For y = 0 To Assessment(z).PosAnswers.GetUpperBound(0)
                                    If Assessment(z).QuestTextAnswer = Assessment(z).PosAnswers(y).AnswerText Then
                                        MyScore = Assessment(z).PosAnswers(y).PointValue '.answerscores[z,.numericanswer[z]]
                                        Exit For
                                    End If
                                Next
                            Else
                                MyScore = Assessment(z).QuestNumericAnswer '.numericanswer[z]
                            End If
                            If MyScore >= Assessment(z).Eval_Stren Then 'evalstren(z) Then
                                If Assessment(z).QuestTextAnswer.ToUpper.Trim = "N/A" Or Assessment(z).QuestTextAnswer.ToUpper.Trim = "NOT APPLICABLE" Then 'upper(trim(.textanswer[z]))=="N/A" or upper(trim(.textanswer[z]))=="NOT APPLICABLE" 
                                Else
                                    StrenLen = StrenLen + 1
                                    If StrenLen > StrenNum Then
                                        StrenRows(1) = Nothing 'Adel(StrenRows, 1)
                                    End If
                                    StrenRows(Math.Min(StrenNum, StrenLen)) = z '[min(thisform.strennum,strenlen)]=z
                                End If
                            End If
                            If MyScore <= Assessment(z).Eval_Need Then '.eval_need[z] 
                                If Assessment(z).QuestTextAnswer.ToUpper.Trim = "N/A" Or Assessment(z).QuestTextAnswer.ToUpper.Trim = "NOT APPLICABLE" Then 'upper(trim(.textanswer[z]))=="N/A" or upper(trim(.textanswer[z]))=="NOT APPLICABLE" 
                                Else
                                    NeedLen = NeedLen + 1
                                    If NeedLen <= NeedNum Then
                                        NeedRows(Math.Min(NeedNum, NeedLen)) = z '[min(thisform.neednum,needlen)]=z
                                    End If
                                End If
                            End If
                        End If
                    Next
                    Dim NeedToHave, InsCmd, UserName, tDate As String
                    tDate = Now.ToShortDateString
                    For z = 0 To Math.Min(StrenNum, StrenLen)
                        'With Thisform.pageframe1.page2.gsel1
                        NeedToHave = Strength_Prefix + " " + pronoun(opengender, Assessment(StrenRows(z)).QuesText) 'Thisform.questext[strenrows[z]])
                        'Don't need to look for this item in the dataset as we have previously emptied the dataset
                        'If Ascan(.dataray, NeedToHave, 1, 0, 5, 15) = 0 Then
                        'Declare .dataray[.rowcount+1,alen(.dataray,2)]
                        '.rowcount = .rowcount + 1
                        UserName = userfirst.Trim + " " + userlast
                        '.dataray[.rowcount,2]=Thisform.assesstitle
                        '    .dataray[.rowcount,3]=''
                        'For y = 1 To Alen(Thisform.sections, 1)
                        '        If strenrows[z]>=Thisform.sections[y,3]  and  strenrows[z]<=Thisform.sections[y,4]
                        '            .dataray[.rowcount,3]=Thisform.sections[y,5]
                        '            .dataray[.rowcount,7]=Thisform.sections[y,6]
                        '        Exit For
                        '    End If
                        'Next
                        '    .dataray[.rowcount,4]=Date()
                        '    .dataray[.rowcount,5]=needtohave
                        '    .dataray[.rowcount,6]=userstafky
                        '    .dataray[.rowcount,8]=getakey("strengths")
                        InsCmd = "INSERT STRENGTHS (DDATE, STRENGTH, STAFF_KEY, ASECTION_KEY, CLIENT_KEY, STRENGTH_KEY) VALUES ('" + tDate.Trim + "', '" + NeedToHave + "', " + userstafky.ToString.Trim + ", " + Assessment(StrenRows(z)).QuestSectKey.ToString.Trim + ", "
                        If FromToDo Then
                            InsCmd = InsCmd + ToDoForm.dsToDoList.Tables(0).Rows(ToDoForm.DataGrid1.CurrentRowIndex)(12).ToString.Trim + ", " + GetaKey("strengths").ToString.Trim + ")"
                        Else
                            InsCmd = InsCmd + openclikey.ToString.Trim + ", " + GetaKey("strengths").ToString.Trim + ")"
                        End If
                        Strengths_Cmd.CommandText = InsCmd
                        Try
                            Strengths_Cmd.ExecuteNonQuery()
                        Catch ex2 As Exception
                        End Try
                        'If FromToDo Then
                        '    ToDoForm.deferredupdatecount = ToDoForm.deferredupdatecount + 1
                        '        Declare todoform.deferredupdates[todoform.deferredupdatecount]
                        '        todoform.deferredupdates[todoform.deferredupdatecount]=inscmd
                        'Else
                        '    mpfform.deferredupdatecount = mpfform.deferredupdatecount + 1
                        '        Declare mpfform.deferredupdates[mpfform.deferredupdatecount]
                        '        mpfform.deferredupdates[mpfform.deferredupdatecount]=inscmd
                        'End If
                        'End If
                        '.List.Requery()
                        'Endwith()
                    Next
                    Load_Strengths_Data()
                    For z = 0 To Math.Min(NeedNum, NeedLen)
                        'With Thisform.pageframe1.page3.gsel1
                        '    needtohave=Thisform.need_prefix+' '+pronoun(opengender,Thisform.questext[needrows[z]])
                        '    If Ascan(.dataray, NeedToHave, 1, 0, 5, 15) = 0 Then
                        '        Declare .dataray[.rowcount+1,alen(.dataray,2)]
                        '        .rowcount = .rowcount + 1
                        '        .dataray[.rowcount,1]=Trim(userfirst)+' '+userlast
                        '        .dataray[.rowcount,2]=Thisform.assesstitle
                        '        .dataray[.rowcount,3]=''
                        '        For y = 1 To Alen(Thisform.sections, 1)
                        '            If needrows[z]>=Thisform.sections[y,3]  and  needrows[z]<=Thisform.sections[y,4]
                        '                .dataray[.rowcount,3]=Thisform.sections[y,5]
                        '                .dataray[.rowcount,7]=Thisform.sections[y,6]
                        '                Exit For
                        '            End If
                        '        Next
                        '        .dataray[.rowcount,4]=Date()
                        '        .dataray[.rowcount,5]=needtohave
                        '        .dataray[.rowcount,6]=userstafky
                        '        .dataray[.rowcount,8]=getakey("needs")
                        InsCmd = "INSERT NEEDS (DDATE, NEED, STAFF_KEY, ASECTION_KEY, CLIENT_KEY, NEED_KEY) VALUES ('" + tDate.Trim + "', '" + NeedToHave + "', " + userstafky.ToString.Trim + ", " + Assessment(StrenRows(z)).QuestSectKey.ToString.Trim + ", "
                        If FromToDo Then
                            InsCmd = InsCmd + ToDoForm.dsToDoList.Tables(0).Rows(ToDoForm.DataGrid1.CurrentRowIndex)(12).ToString.Trim + ", " + GetaKey("needs").ToString.Trim + ")"
                        Else
                            InsCmd = InsCmd + openclikey.ToString.Trim + ", " + GetaKey("needs").ToString.Trim + ")"
                        End If
                        Needs_Cmd.CommandText = InsCmd
                        Try
                            Needs_Cmd.ExecuteNonQuery()
                        Catch ex As Exception
                        End Try
                        'If FromToDo Then
                        '    ToDoForm.deferredupdatecount = ToDoForm.deferredupdatecount + 1
                        '            Declare todoform.deferredupdates[todoform.deferredupdatecount]
                        '            todoform.deferredupdates[todoform.deferredupdatecount]=inscmd
                        'Else
                        '    mpfform.deferredupdatecount = mpfform.deferredupdatecount + 1
                        '            Declare mpfform.deferredupdates[mpfform.deferredupdatecount]
                        '            mpfform.deferredupdates[mpfform.deferredupdatecount]=inscmd
                        'End If
                        'End If
                        '.List.Requery()
                        'Endwith()
                    Next
                    Load_Needs_Data()
                    'End with
                    With AssessorForm
                        If .DataGrid2.CurrentRowIndex >= 0 And (Not "" = .ds_Needs.Tables(0).Rows(Math.Max(0, .DataGrid2.CurrentRowIndex))(0)) Then ' .List.ListIndex>0  and  ( not  ""=.dataray[.list.listindex,1])
                            .g2_Edit.Enabled = True
                            .g2_Delete.Enabled = True
                        Else
                            .g2_Edit.Enabled = False
                            .g2_Delete.Enabled = False
                        End If
                        'End With
                        'With Thisform.pageframe1.page2.gsel1
                        If .DataGrid1.CurrentRowIndex >= 0 And (Not "" = .ds_Strengths.Tables(0).Rows(Math.Max(0, .DataGrid1.CurrentRowIndex))(0)) Then '.List.ListIndex>0  and  ( not  ""=.dataray[.list.listindex,1])
                            .g1_Edit.Enabled = True
                            .g1_Delete.Enabled = True
                        Else
                            .g1_Edit.Enabled = False
                            .g1_Delete.Enabled = False
                        End If
                        'End With
                        'Thisform.pageframe1.page2.Refresh()
                        'Thisform.pageframe1.page3.Refresh()
                        'acopy(thisform.new_numeric_answer, thisform.orig_numeric_answer)
                        For z = 0 To NewAnswers.GetUpperBound(0)
                            OriginalAnswers(z).NumericAnswer = NewAnswers(z).NumericAnswer
                            OriginalAnswers(z).TextAnswer = NewAnswers(z).TextAnswer
                        Next
                        'acopy(thisform.new_text_answer, thisform.orig_text_answer)
                        FirstTimeThru = False
                    End With
                End If
            End If
        End If
        '0. rtrim(staff.ffirst)+' '+staff.llast as staffull, 
        '1. assessments.title, 
        '2. assessment_section_done.sectioname, 
        '3. strengths.ddate, 
        '4. strengths.strength, 
        '5. strengths.staff_key, 
        '6. strengths.asection_key, 
        '7. strengths.strength_key 

        '0. rtrim(staff.ffirst)+' '+staff.llast as staffull, 
        '1. assessments.title, 
        '2. assessment_section_done.sectioname, 
        '3. needs.ddate, 
        '4. needs.need, 
        '5. needs.staff_key, 
        '6. needs.asection_key, 
        '7. needs.need_key 

    End Sub
    Private Sub SaveScores()

        Dim z, y, zsc, CurrSection, TotalScore, TotalMax, SectionScore, SectionMax, AnswerKey As Integer
        Dim AnswerFound As Boolean
        CurrSection = 0
        '* thisform.sections array colums Sectionkey, section number, startrow, endrow, section name, asection_key, cumulative score, cumulative possible score
        TotalScore = 0
        TotalMax = 0
        AnswerScore = 0
        SectionScore = 0
        SectionMax = 0
        Dim UpCmd, InCmd As String
        With Me
            If Asmdone_Key > 0 And Not InsertAssessmentsDone Then
                UpCmd = "UPDATE ASSESSMENTS_DONE SET ASSESSMENT_KEY=" + Assessment_Key.ToString.Trim + ", SCORE=" + TotalScore.ToString.Trim + ",MAX_SCORE="
                UpCmd = UpCmd + TotalMax.ToString.Trim + " WHERE ASMDONE_KEY=" + Asmdone_Key2.ToString.Trim
                'If Type("mpfform") = "O" Then
                '    mpfform.deferredupdatecount = mpfform.deferredupdatecount + 1
                '    declare mpfform.deferredupdates[mpfform.deferredupdatecount]
                '    mpfform.deferredupdates[mpfform.deferredupdatecount]=upcmd
                'Else
                '    If Type("todoform") = "O" Then
                '        ToDoForm.deferredupdatecount = ToDoForm.deferredupdatecount + 1
                '        declare todoform.deferredupdates[todoform.deferredupdatecount]
                '        todoform.deferredupdates[todoform.deferredupdatecount]=upcmd
                '    End If
                'End If
                Needs_Cmd.CommandText = UpCmd
                Try
                    Needs_Cmd.ExecuteNonQuery()
                Catch ex As Exception
                End Try
            Else
                '*.asmdone_key=getakey("ASSESSMENTS_DONE")
                InCmd = "INSERT ASSESSMENTS_DONE (ASSESSMENT_KEY, SCORE, MAX_SCORE, DDATE, CLIENT_KEY, ASMDONE_KEY)  VALUES (" + Assessment_Key.ToString.Trim + ", " + TotalScore.ToString.Trim + ", " + TotalMax.ToString.Trim
                If FromToDo Then
                    InCmd = InCmd + ", '" + Now.ToShortDateString.Trim + "', " + ToDoForm.dsToDoList.Tables(0).Rows(ToDoForm.DataGrid1.CurrentRowIndex)(12).ToString.Trim + ", " + Asmdone_Key2.ToString.Trim + ")"
                Else
                    InCmd = InCmd + ", '" + Now.ToShortDateString.Trim + "', " + openclikey.ToString.Trim + ", " + Asmdone_Key2.ToString.Trim + ")"
                End If
                'If Type("mpfform") = "O" Then
                '    mpfform.deferredupdatecount = mpfform.deferredupdatecount + 1
                '    declare mpfform.deferredupdates[mpfform.deferredupdatecount]
                '    mpfform.deferredupdates[mpfform.deferredupdatecount]=incmd
                'Else
                '    If Type("todoform") = "O" Then
                '        ToDoForm.deferredupdatecount = ToDoForm.deferredupdatecount + 1
                '        declare todoform.deferredupdates[todoform.deferredupdatecount]
                '        todoform.deferredupdates[todoform.deferredupdatecount]=incmd
                '    End If
                'End If
                Needs_Cmd.CommandText = InCmd
                Try
                    Needs_Cmd.ExecuteNonQuery()
                Catch ex As Exception
                End Try
            End If
            'If FromToDo Then
            '    insertsectionsat = ToDoForm.deferredupdatecount + 1
            'Else
            '    insertsectionsat = mpfform.deferredupdatecount + 1
            'End If
            Dim zscore As Integer
            For z = 0 To Assessment.GetUpperBound(0)
                zscore = 0
                If Assessment(z).QuestTextAnswer.ToUpper.Trim = "N/A" Or Assessment(z).QuestTextAnswer.ToUpper.Trim = "NOT APPLICABLE" Then 'upper(trim(.textanswer[z]))=="N/A" or upper(trim(.textanswer[z]))=="NOT APPLICABLE" 
                Else
                    If Assessment(z).QuestNumericAnswer > 0 Then
                        'If Assessment(z).QuestControl.ToLower = "combobox" Then
                        '    zscore=.answerscores[z,.numericanswer[z]]
                        'Else
                        '    zscore=.numericanswer[z]
                        'End If
                        zscore = (Assessment(z).QuestNumericAnswer)
                    End If
                    '* thisform.sections array colums 
                    '   Sectionkey, 
                    '   section number, 
                    '   startrow, endrow, 
                    '   section name, 
                    '   asection_key, 
                    '   cumulative score, 
                    '   cumulative possible score
                    Sections(CurrSection).Score = Sections(CurrSection).Score + zscore
                    Sections(CurrSection).PossibleScore = Sections(CurrSection).PossibleScore + MaxScore(z)
                    TotalScore = Sections(CurrSection).Score + zscore
                    TotalMax = Sections(CurrSection).PossibleScore + MaxScore(z)
                End If
                If z = Sections(CurrSection).SectionName Then
                    If Sections(CurrSection).Score > 0 Then
                        UpCmd = "UPDATE ASSESSMENT_SECTION_DONE SET SECTIONAME='" + Sections(CurrSection).SectionName.Trim.Replace(Chr(39), Chr(34)) + "', SECTION_KEY=" + Sections(CurrSection).SectionKey.ToString.Trim + ", SCORE=" + Sections(CurrSection).Score.ToString.Trim + ",MAX_SCORE="
                        UpCmd = UpCmd + Sections(CurrSection).PossibleScore.ToString.Trim + ",ASMDONE_KEY=" + Asmdone_Key2.ToString.Trim + " WHERE ASECTION_KEY=" + Sections(CurrSection).aSectionKey.ToString.Trim
                        'If Type("mpfform") = "O" Then
                        '    mpfform.deferredupdatecount = mpfform.deferredupdatecount + 1
                        '    declare mpfform.deferredupdates[mpfform.deferredupdatecount]
                        '    ains(mpfform.deferredupdates, insertsectionsat)
                        '    mpfform.deferredupdates([insertsectionsat] = UpCmd)
                        'Else
                        '    If Type("todoform") = "O" Then
                        '        ToDoForm.deferredupdatecount = ToDoForm.deferredupdatecount + 1
                        '        declare todoform.deferredupdates[todoform.deferredupdatecount]
                        '        ains(ToDoForm.deferredupdates, insertsectionsat)
                        '        ToDoForm.deferredupdates([insertsectionsat] = UpCmd)
                        '    End If
                        'End If
                        Needs_Cmd.CommandText = UpCmd
                        Try
                            Needs_Cmd.ExecuteNonQuery()
                        Catch ex As Exception
                        End Try
                    Else
                        Sections(CurrSection).aSectionKey = Sections(CurrSection).ReservedaSectionKey
                        InCmd = "INSERT ASSESSMENT_SECTION_DONE (SECTIONAME, SECTION_KEY, SCORE, MAX_SCORE, ASMDONE_KEY, ASECTION_KEY)  VALUES ('"
                        InCmd = InCmd + Sections(CurrSection).SectionName.Trim.Replace(Chr(39), Chr(34)) + "', " + Sections(CurrSection).SectionKey.ToString.Trim + ", "
                        InCmd = InCmd + Sections(CurrSection).Score.ToString.Trim + ", " + Sections(CurrSection).PossibleScore.ToString.Trim + ", " + Asmdone_Key2.ToString.Trim + ", " + Sections(CurrSection).aSectionKey.ToString.Trim + ")"
                        'If Type("mpfform") = "O" Then
                        '    mpfform.deferredupdatecount = mpfform.deferredupdatecount + 1
                        '    declare mpfform.deferredupdates[mpfform.deferredupdatecount]
                        '    ains(mpfform.deferredupdates, insertsectionsat)
                        '    mpfform.deferredupdates([insertsectionsat] = InCmd)
                        'Else
                        '    If Type("todoform") = "O" Then
                        '        ToDoForm.deferredupdatecount = ToDoForm.deferredupdatecount + 1
                        '        declare todoform.deferredupdates[todoform.deferredupdatecount]
                        '        ains(ToDoForm.deferredupdates, insertsectionsat)
                        '        ToDoForm.deferredupdates([insertsectionsat] = InCmd)
                        '    End If
                        'End If
                        Needs_Cmd.CommandText = InCmd
                        Try
                            Needs_Cmd.ExecuteNonQuery()
                        Catch ex As Exception
                        End Try
                    End If
                    CurrSection = CurrSection + 1
                End If
                'if assessment(z).QuestNumericAnswer<>.beforenumeric_answer[z]  or  .beforetext_answer[z]<>.textanswer[z]  or  .answerkey[z]=0
                '                currasec = 0
                '                For zsc = 1 To .SectionCount
                '    if .sections[zsc,3]<=z  and  .sections[zsc,4]>=z
                '      if .sections[zsc,6]>0
                '        currasec=.sections[zsc,6]
                '                        Else
                '        currasec=.sections[zsc,9]
                '                        End If
                '                    End If
                '                Next
                AnswerFound = False
                For y = 0 To Assessment(z).PosAnswers.GetUpperBound(0)
                    If Assessment(z).QuestTextAnswer.Trim = Assessment(z).PosAnswers(y).AnswerText.Trim Then
                        AnswerFound = True
                        Exit For
                    End If
                Next
                If Assessment(z).QuestTextAnswer.Trim <> "" OrElse Not Assessment(z).QuestNumericAnswer.Equals(System.DBNull.Value) Then '.answerkey[z]>0
                    If AnswerFound Then
                        UpCmd = "UPDATE ASSESSMENT_ANSWERS SET NUMERIC_ANSWER=" + IIf(Assessment(z).QuestNumericAnswer.Equals(System.DBNull.Value), "0", Assessment(z).QuestNumericAnswer.ToString.Trim) + ", TEXT_ANSWER='" + Assessment(z).QuestTextAnswer.Trim.Replace(Chr(39), Chr(34)) + "', SCORE=" + zscore.ToString.Trim + ",MAX_SCORE=" + MaxScore(z).ToString.Trim
                        UpCmd = UpCmd + ", QUEST_KEY=" + Assessment(z).QuestKey.ToString.Trim + " WHERE ASMANSWER_KEY=" + Assessment(z).PosAnswers(y).AnswerKey.ToString.Trim
                    End If
                    'If Type("mpfform") = "O" Then
                    '    mpfform.deferredupdatecount = mpfform.deferredupdatecount + 1
                    '    declare mpfform.deferredupdates[mpfform.deferredupdatecount]
                    '    mpfform.deferredupdates[mpfform.deferredupdatecount]=upcmd
                    'Else
                    '    If Type("todoform") = "O" Then
                    '        ToDoForm.deferredupdatecount = ToDoForm.deferredupdatecount + 1
                    '        declare todoform.deferredupdates[todoform.deferredupdatecount]
                    '        todoform.deferredupdates[todoform.deferredupdatecount]=upcmd
                    '    End If
                    'End If
                    Needs_Cmd.CommandText = UpCmd
                    Try
                        Needs_Cmd.ExecuteNonQuery()
                    Catch ex As Exception
                    End Try
                Else
                    AnswerKey = GetaKey("ASSESSMENT_ANSWERS")
                    If AnswerFound Then
                        InCmd = "INSERT ASSESSMENT_ANSWERS (NUMERIC_ANSWER, TEXT_ANSWER, SCORE, MAX_SCORE, QUEST_KEY, ASECTION_KEY, ASMANSWER_KEY)  VALUES (" + Assessment(z).QuestNumericAnswer.ToString.Trim + ", '" + Assessment(z).QuestTextAnswer.Trim.Replace(Chr(39), Chr(34)) + "', " + zscore.ToString.Trim
                        InCmd = InCmd + ", " + MaxScore(z).ToString.Trim + ", " + Assessment(z).QuestKey.ToString.Trim + ", " + Sections(CurrSection).aSectionKey + ", " + Assessment(z).PosAnswers(y).AnswerKey.ToString.Trim + ")"
                        'If Type("mpfform") = "O" Then
                        '    mpfform.deferredupdatecount = mpfform.deferredupdatecount + 1
                        '    declare mpfform.deferredupdates[mpfform.deferredupdatecount]
                        '    mpfform.deferredupdates[mpfform.deferredupdatecount]=incmd
                        'Else
                        '    If Type("todoform") = "O" Then
                        '        ToDoForm.deferredupdatecount = ToDoForm.deferredupdatecount + 1
                        '        declare todoform.deferredupdates[todoform.deferredupdatecount]
                        '        todoform.deferredupdates[todoform.deferredupdatecount]=incmd
                        '    End If
                        'End If
                        Needs_Cmd.CommandText = InCmd
                        Try
                            Needs_Cmd.ExecuteNonQuery()
                        Catch ex As Exception
                        End Try
                    End If
                End If
            Next
            'acopy(.numericanswer, .beforenumeric_answer)
            'acopy(.textanswer, .beforetext_answer)
            WriteNote()
        End With

    End Sub
    Private Sub WriteNote()
        Dim z, y, oasdq, oaaq, oaq, scount, aslen, ncount, MyScore As Integer
        Dim sCountB4, nCountB4, tCountB4, ImproveCount, RegressCount As Integer
        Dim gNote As MsgBoxResult
        Dim TextFirst, TextSumary, maNote, cr, odbq As String
        Dim AnswerFound, ReDo As Boolean
        Dim Improvers() As String
        Dim Regressers() As String
        Dim mCompleted As Date
        Dim PctNow, PctB4 As Double

        With Me
            If FromToDo Then
                If GetsaNote And "" = ToDoForm.dsToDoList.Tables(0).Rows(ToDoForm.DataGrid1.CurrentRowIndex)(11) Then 'todoform.pageframe1.page1.gsel1.dataray[todoform.pageframe1.page1.gsel1.list.listindex,12]
                    gNote = MsgBox("Generate a note from the assessment results?", MsgBoxStyle.Question + MsgBoxStyle.YesNo, "System Generated Note?")
                    If gNote = MsgBoxResult.Yes Then
                        GetsaNote = True
                    Else
                        GetsaNote = False
                    End If
                End If
            Else
                If GetsaNote And "" = mpfform.dsservobj.Tables(0).rows(mpfform.DataGrid2.CurrentRowIndex)(9) Then 'mpfform.gsel2.dataray[mpfform.gsel2.list.listindex,10]
                    gNote = MsgBox("Generate a note from the assessment results?", MsgBoxStyle.Question + MsgBoxStyle.YesNo, "System Generated Note?")
                    If gNote = MsgBoxResult.Yes Then
                        GetsaNote = True
                    Else
                        GetsaNote = False
                    End If
                End If
            End If
            If GetsaNote Then
                scount = 0
                aslen = 0
                ncount = 0
                sCountB4 = 0
                nCountB4 = 0
                tCountB4 = 0
                ImproveCount = 0
                RegressCount = 0
                TextFirst = "" <> Assessment(0).QuestTextAnswer '.textanswer[1] 
                TextSumary = ""
                maNote = ""
                GetsEval = False
                For z = 0 To Assessment.GetUpperBound(0) '.QuestCount
                    'if lower(.questcontrol[z].baseclass)="editbox"  and  ""<>.textanswer[z]  and  .evaluate[z]
                    If Assessment(z).QuestControl.ToLower.Trim = "editbox" And "" <> Assessment(z).QuestTextAnswer And Assessment(z).Evaluate Then
                        TextSumary = TextSumary + Assessment(z).QuesText.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + Assessment(z).QuestTextAnswer.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + Chr(13) + Chr(10)
                    End If
                    If Assessment(z).Evaluate And Assessment(z).QuestControl.ToLower.Trim <> "editbox" Then
                        GetsEval = True
                        aslen = aslen + 1
                        UsingAnswerScores = False
                        For y = 0 To Assessment(z).PosAnswers.GetUpperBound(0) ' Alen(.AnswerScores, 2)
                            If Assessment(z).PosAnswers(y).PointValue > 0 Then '.answerscores[z,y]>0
                                UsingAnswerScores = True
                                Exit For
                            End If
                        Next
                        If UsingAnswerScores Then
                            AnswerFound = False
                            For y = 0 To Assessment(z).PosAnswers.GetUpperBound(0)
                                If Assessment(z).QuesText = Assessment(z).PosAnswers(y).AnswerText Then
                                    AnswerFound = True
                                    Exit For
                                End If
                            Next
                            If AnswerFound Then
                                MyScore = Assessment(z).PosAnswers(y).PointValue '.answerscores[z,.numericanswer[z]]
                            End If
                        Else
                            MyScore = Assessment(z).QuestNumericAnswer '.numericanswer[z]
                        End If
                        If MyScore >= Assessment(z).Eval_Stren Then
                            scount = scount + 1
                        End If
                        If MyScore <= Assessment(z).Eval_Need Then
                            ncount = ncount + 1
                        End If
                    End If
                Next
                cr = Chr(13) + Chr(10)
                If FromToDo Then
                    odbq = "select top 1 target, completed,startdate, assessment_key, asmdone_key from servobj where objno='" + ToDoForm.dsToDoList.Tables(0).Rows(ToDoForm.DataGrid1.CurrentRowIndex)(0) + "' and target<'"
                    odbq = odbq + ToDoForm.dsToDoList.Tables(0).Rows(ToDoForm.DataGrid1.CurrentRowIndex)(4) + "' and assessment_key=" + Assessment_Key.ToString.Trim + " order by target desc"
                Else
                    odbq = "select top 1 target, completed,startdate, assessment_key, asmdone_key from servobj where objno='" + mpfform.dsservobj.Tables(0).rows(mpfform.DataGrid2.CurrentRowIndex)(0) + "' and target<'" + mpfform.dsservobj.Tables(0).rows(mpfform.DataGrid2.CurrentRowIndex)(4)
                    odbq = odbq + "' and assessment_key=" + Assessment_Key.ToString.Trim + " order by target desc"
                End If
                Try
                    Stuff_Connection.Open()
                    Stuff_Cmd = Stuff_Connection.CreateCommand
                Catch ex As Exception
                End Try

                Dim da_Stuff As New OdbcDataAdapter
                Dim ds_Stuff As New DataSet
                Try
                    Stuff_Cmd.CommandText = odbq
                    da_Stuff.SelectCommand = Stuff_Cmd
                    da_Stuff.Fill(ds_Stuff, "odbq")
                Catch ex As Exception
                End Try
                '0. target, 
                '1. completed, 
                '2. startdate, 
                '3. Assessment_Key, 
                '4. Asmdone_Key
                If TextFirst Then
                    maNote = maNote + TextSumary
                End If
                If GetsEval Then
                    If ds_Stuff.Tables("odbq").Rows.Count = 0 Then 'oDoneBefore.eof Then
                        maNote = maNote + "This is the first time this assessment instrument has been done for " + openfirst.Trim + (" " + openmiddle.Trim).Trim + " " + openlast.Trim + ".  " + (100 * scount / aslen).ToString.Trim + " percent of the items are classified as strengths." + cr
                    Else
                        oaq = "select score, max_score, numquest, numstrengths, numneeds from assessments_done where asmdone_key=" + ds_Stuff.Tables("odbq").Rows(0)(4).ToString.Trim
                        Try
                            Stuff_Cmd.CommandText = oaq
                            da_Stuff.SelectCommand = Stuff_Cmd
                            da_Stuff.Fill(ds_Stuff, "AsmDone")
                        Catch ex As Exception
                        End Try
                        oasdq = "select asection_key, sectioname, score, max_score, numquest, numstrengths, numneeds from assessment_section_done where asmdone_key=" + ds_Stuff.Tables("odbq").Rows(0)(4).ToString.Trim
                        Try
                            Stuff_Cmd.CommandText = oasdq
                            da_Stuff.SelectCommand = Stuff_Cmd
                            da_Stuff.Fill(ds_Stuff, "SectionDone")
                        Catch ex As Exception
                        End Try
                        '0. asection_key, 
                        '1. sectioname, 
                        '2. score, 
                        '3. max_score, 
                        '4. numquest, 
                        '5. numstrengths, 
                        '6. numneeds
                        If ds_Stuff.Tables("SectionDone").Rows.Count > 0 Then
                            Dim k, FoundAt As Integer
                            Dim Found As Boolean
                            Dim ds_Answers As DataSet
                            For k = 0 To ds_Stuff.Tables("SectionDone").Rows.Count - 1
                                oaaq = "select quest_key, asmanswer_key, score, max_score, evaluated, is_strength, is_need from assessment_answers where asection_key=" + ds_Stuff.Tables("SectionDone").Rows(k)(0).ToString.Trim 'LTrim(Str(oasmsectiondone.fields("asection_key").value))
                                Try
                                    ds_Answers.Clear()
                                Catch ex As Exception
                                End Try
                                Try
                                    Stuff_Cmd.CommandText = oasdq
                                    da_Stuff.SelectCommand = Stuff_Cmd
                                    da_Stuff.Fill(ds_Answers, "Answers")
                                Catch ex As Exception
                                End Try
                                If ds_Answers.Tables("Answers").Rows.Count > 0 Then 'Not oAsmAnswer.eof Then
                                    If ds_Answers.Tables("Answers").Rows(0)(4) Then ' .fields("evaluated").value Then
                                        tCountB4 = tCountB4 + 1
                                    End If
                                    If ds_Answers.Tables("Answers").Rows(0)(5) Then 'oAsmAnswer.fields("is_strength").value Then
                                        sCountB4 = sCountB4 + 1
                                    End If
                                    If ds_Answers.Tables("Answers").Rows(0)(6) Then ' oAsmAnswer.fields("is_need").value Then
                                        nCountB4 = nCountB4 + 1
                                    End If
                                    Found = False
                                    For FoundAt = 0 To Assessment.GetUpperBound(0)
                                        If ds_Answers.Tables("Answers").Rows(0)(0) = Assessment(FoundAt).QuestKey Then
                                            Found = True
                                            Exit For
                                        End If
                                    Next
                                    'FoundAt = ascan(.questkey, oAsmAnswer.fields("quest_key").value)
                                    If Found AndAlso Assessment(FoundAt).Evaluate Then 'foundat>0  and  .evaluate[foundat]
                                        If ds_Answers.Tables("Answers").Rows(0)(2) > Assessment(FoundAt).QuestNumericAnswer Then 'oAsmAnswer.fields("score").value>.numericanswer[foundat]
                                            If Improvers Is Nothing Then
                                                ReDim Improvers(0)
                                            Else
                                                ReDim Preserve Improvers(ImproveCount)
                                            End If
                                            Improvers(ImproveCount) = Assessment(FoundAt).QuesText '.questext[foundat]
                                            ImproveCount = ImproveCount + 1
                                        End If
                                        If ds_Answers.Tables("Answers").Rows(0)(2) < Assessment(FoundAt).QuestNumericAnswer Then 'oAsmAnswer.fields("score").value<.numericanswer[foundat]
                                            If Regressers Is Nothing Then
                                                ReDim Regressers(0)
                                            Else
                                                ReDim Preserve Regressers(RegressCount)
                                            End If
                                            Regressers(RegressCount) = Assessment(FoundAt).QuesText
                                            RegressCount = RegressCount + 1
                                        End If
                                    End If
                                End If
                            Next
                        End If
                        mCompleted = ds_Stuff.Tables("odbq").Rows(0)(1) 'ttod(oDoneBefore.fields("completed").value)
                        If FromToDo Then
                            If mCompleted = #1/1/1900# Or ToDoForm.completed.value = #1/1/1900# Then
                                mCompleted = Now
                            End If
                        Else
                            If mCompleted = #1/1/1900# Or mpfform.completed.value = #1/1/1900# Then
                                mCompleted = Now
                            End If
                        End If
                        maNote = maNote + "This assessment instrument was last done for " + openfirst.Trim + (" " + openmiddle.Trim).Trim + " " + openlast.Trim + " on " + GetMonthName(mCompleted) + " " + DatePart(DateInterval.Day, mCompleted).ToString.Trim + ", " + DatePart(DateInterval.Year, mCompleted).ToString.Trim + ".  "
                        If aslen > 0 And tCountB4 > 0 Then
                            maNote = maNote + "The percentage of items classified as strengths "
                            PctNow = 100 * scount / aslen
                            PctB4 = 100 * sCountB4 / tCountB4
                            If PctNow > PctB4 Then
                                maNote = maNote + "improved from " + PctB4.ToString.Trim + "% to " + PctNow.ToString.Trim + "%." + cr
                            ElseIf PctNow = PctB4 Then
                                maNote = maNote + "remained at " + PctB4.ToString.Trim + "%.  "
                            ElseIf PctNow < PctB4 Then
                                maNote = maNote + "fell from " + PctB4.ToString.Trim + "% to " + PctNow.ToString.Trim + "%." + cr
                            End If
                        End If
                        If ImproveCount > 0 Then
                            maNote = maNote + "Items which improved are:" + cr
                            For z = 0 To Improvers.GetUpperBound(0) 'ImproveCount
                                maNote = maNote + "  " + Improvers(z).Trim + cr
                            Next
                        End If
                        If RegressCount > 0 Then
                            maNote = maNote + "Items which regressed are:" + cr
                            For z = 0 To Regressers.GetUpperBound(0) 'RegressCount
                                maNote = maNote + "  " + Regressers(z).Trim + cr
                            Next
                        End If
                    End If
                    Dim za As Integer
                    If ds_Strengths.Tables(0).Rows.Count > 0 Then '.pageframe1.page2.gsel1.rowcount > 0 Then
                        maNote = maNote + "Some strengths are:" + cr
                        For za = 0 To ds_Strengths.Tables(0).Rows.Count - 1 '.pageframe1.page2.gsel1.rowcount
                            maNote = maNote + "  " + ds_Strengths.Tables(0).Rows(za)(4).ToString.Trim + cr 'trim(.pageframe1.page2.gsel1.dataray[za,5])+cr
                        Next
                    End If

                    If ds_Needs.Tables(0).Rows.Count > 0 Then '.pageframe1.page3.gsel1.rowcount > 0 Then
                        maNote = maNote + "Notable needs are:" + cr
                        For za = 0 To ds_Needs.Tables(0).Rows.Count - 1 '.pageframe1.page3.gsel1.rowcount
                            maNote = maNote + "  " + ds_Needs.Tables(0).Rows(za)(4).ToString.Trim + cr 'trim(.pageframe1.page3.gsel1.dataray[za,5])+cr
                        Next
                    End If

                End If

                If Not TextFirst Then
                    maNote = maNote + TextSumary
                End If
                ReDo = False
                Dim AskReDo As MsgBoxResult
                If FromToDo Then
                    'if ""=todoform.pageframe1.page1.gsel1.dataray[todoform.pageframe1.page1.gsel1.list.listindex,12]
                    If "" = ToDoForm.dsToDoList.Tables(0).Rows(ToDoForm.DataGrid1.CurrentRowIndex)(11) Then
                        ReDo = True
                    Else
                        'if manote=todoform.pageframe1.page1.gsel1.dataray[todoform.pageframe1.page1.gsel1.list.listindex,12]
                        If maNote = ToDoForm.dsToDoList.Tables(0).Rows(ToDoForm.DataGrid1.CurrentRowIndex)(11) Then
                            ReDo = False
                        Else
                            AskReDo = MsgBox("Notes already exist.  Replace them?", MsgBoxStyle.Question + MsgBoxStyle.YesNo, "Overwrite existing note?")
                            If AskReDo = MsgBoxResult.Yes Then
                                ReDo = True
                            Else
                                ReDo = False
                            End If
                        End If
                    End If
                Else
                    'if ''=mpfform.gsel2.dataray[mpfform.gsel2.list.listindex,10]
                    If "" = mpfform.dsservobj.Tables(0).rows(mpfform.DataGrid2.CurrentRowIndex)(9) Then
                        ReDo = True
                    Else
                        'if manote==mpfform.gsel2.dataray[mpfform.gsel2.list.listindex,10]
                        If maNote = mpfform.dsservobj.Tables(0).rows(mpfform.DataGrid2.CurrentRowIndex)(9) Then
                            ReDo = False
                        Else
                            AskReDo = MsgBox("Notes already exist.  Replace them?", MsgBoxStyle.Question + MsgBoxStyle.YesNo, "Overwrite existing note?")
                            If AskReDo = MsgBoxResult.Yes Then
                                ReDo = True
                            Else
                                ReDo = False
                            End If
                        End If
                    End If
                End If
                If ReDo Then
                    If FromToDo Then
                        'todoform.pageframe1.page1.gsel1.dataray[todoform.pageframe1.page1.gsel1.list.listindex,12]=manote
                        ToDoForm.dsToDoList.Tables(0).Rows(ToDoForm.DataGrid1.CurrentRowIndex)(11) = maNote
                        'ToDoForm.pageframe1.page1.notes_Edit.refresh()
                    Else
                        'mpfform.gsel2.dataray[mpfform.gsel2.list.listindex,10]=manote
                        mpfform.dsservobj.Tables(0).rows(mpfform.DataGrid2.CurrentRowIndex)(9) = maNote
                        'mpfform.edit2.refresh()
                    End If
                End If
            End If
        End With

    End Sub

    Friend Sub ActionOnHTextBox1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With AssessorForm
            TextToCheck = .HTextBox1.Text
            ControlBeingChecked = .HTextBox1
            .MyBase.btnSpellChkr.Enabled = True

        End With 'AssessorForm
    End Sub 'ActionOnHTextBox1_GotFocus

    Friend Sub ActionOnHTextBox3_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With AssessorForm
            TextToCheck = .HTextBox3.Text
            ControlBeingChecked = .HTextBox3
            .MyBase.btnSpellChkr.Enabled = True

        End With 'AssessorForm
    End Sub 'ActionOnHTextBox3_GotFocus

    Friend Sub ActionOnHTextBox4_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With AssessorForm
            TextToCheck = .HTextBox4.Text
            ControlBeingChecked = .HTextBox4
            .MyBase.btnSpellChkr.Enabled = True

        End With 'AssessorForm
    End Sub 'ActionOnHTextBox4_GotFocus

    Friend Sub ActionOnHTextBox5_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With AssessorForm
            TextToCheck = .HTextBox5.Text
            ControlBeingChecked = .HTextBox5
            .MyBase.btnSpellChkr.Enabled = True

        End With 'AssessorForm
    End Sub 'ActionOnHTextBox5_GotFocus

    Friend Sub ActionDisableSpellChkr(ByVal sender As System.Object, ByVal e As System.EventArgs)

        AssessorForm.MyBase.btnSpellChkr.Enabled = False

    End Sub 'ActionDisableSpellChkr


End Class
