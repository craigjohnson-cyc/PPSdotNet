Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection
Public Class cusBehaviorRecommendations

    Friend WithEvents oMainForm As PPSDotNet.Form1
    Private oRecommendations As cntRecommendations

    'Data Adapters
    Friend daRecomendations As New OdbcDataAdapter
    Friend daStuff As New OdbcDataAdapter

    'Data Sets
    Friend dsRecomendations As New DataSet
    Friend dsStuff As New DataSet

    'Connections
    Private RecomendationsConnection As New OdbcConnection(strconn)
    Private StuffConnection As New OdbcConnection(strconn)

    'ODBC Commands
    Private RecomendationsCmd As OdbcCommand
    Private StuffCmd As OdbcCommand

    'ODBC Transactions
    Dim RecomendationsTrans As OdbcTransaction
    Dim StuffTrans As OdbcTransaction

    'Transaction and connection Flags
    Friend RecomendationsTransCommitted As Boolean
    Friend StuffConnectionOpen As Boolean

    'Friend origHeight As Integer
    'Friend origWidth As Integer
    'Friend MouseIsDown = 0

    Friend CanInsertRecomendations As Boolean
    Friend CanEditRecomendations As Boolean
    Friend CanDeleteRecomendations As Boolean


    Friend Structure struServObj
        Friend ObjTitle As String
        Friend ObjNo As String
        Friend Title As String
        Friend ServObj_key As String
        Friend nServObj_key As Integer
    End Structure

    Friend Structure struServObj2
        Friend ObjNo As String
        Friend ServObj_key As String
        Friend nServObj_key As Integer
    End Structure

    Friend Structure struTobj
        Friend TObjTitle As String
        Friend ObjNo As String
        Friend ProgTitle As String
        Friend Obj_key As String
        Friend nObj_key As Integer
    End Structure

    Friend Structure struTobj2
        Friend ObjNo As String
        Friend Obj_key As String
        Friend nObj_key As Integer
    End Structure

    Friend Structure struAssisDev
        Friend DeviceType As String
        Friend AssisDev_key As String
        Friend nAssisDev_key As Integer
    End Structure

    Friend StatusRay(5) As String
    Friend TypeRay(7) As String
    Friend allservobj(0) As struServObj
    Friend allservobj2(0) As struServObj2
    Friend alltobj(0) As struTobj
    Friend alltobj2(0) As struTobj2
    Friend allassisdev(0) As struAssisDev
    Friend behaviorplanchoice(0) As String
    Friend servobjchoice(1) As String
    Friend objchoice(1) As String
    Friend assisdevchoice(1) As String
    Friend behaviorplantitle(0) As String
    Friend behaviorplankey(0) As String
    Friend DisciplineRay(0) As String
    Friend InEdit As Boolean

    Friend past As Boolean
    Friend fromgoals As Boolean
    Friend fromassess As Boolean
    Friend fromrec As Boolean
    Friend observe As Boolean

    Friend AllStaffTable As New DataTable

    Private nCurrentCli As Integer = -9

    Friend Sub ActionOnRecommendations_Load(ByRef oCtrl As cntRecommendations, ByRef oForm As PPSDotNet.Form1)

        oRecommendations = oCtrl
        oMainForm = oForm


        ' Bind the various container controls 
        ' to procedures of this class
        '------------------------------------
        PerformLogicBindings()

        'Set SQL Transaction Flags
        '-------------------------
        RecomendationsTransCommitted = True

        If openclikey <> nCurrentCli Then
            If nCurrentCli = -9 Then
                'Load Data
                '---------
                MakeRays()
                LoadRecomendations()

                'Initial load, format container
                '------------------------------
                FormatContainer()
            Else
                'Empty all datasets
                '------------------
                dsRecomendations.Clear()

                'Load Data
                '---------
                LoadRecomendations()

            End If
            nCurrentCli = openclikey

        Else
            'Restablish the SQL Transactions
            '-------------------------------
            StartRecommendationsTransaction()
            'just redisplay the CliScres container
            '-------------------------------------
        End If


        '.ShowDialog()
        oRecommendations.Visible = True
        oRecommendations.btnSpellChkr.Enabled = False



    End Sub 'ActionOnRecommendations_Load

    Private Sub PerformLogicBindings()
        With oRecommendations
            AddHandler .GSel1.DataGrid.CurrentCellChanged, AddressOf ActionOn_Gsel1_DataGrid_CurrentCellChanged
            AddHandler .GSel1.gInsert.Click, AddressOf ActionOn_Gsel1_Insert_Click
            AddHandler .GSel1.gEdit.Click, AddressOf ActionOn_Gsel1_Edit_Click
            AddHandler .GSel1.gDelete.Click, AddressOf ActionOn_Gsel1_Delete_Click
            AddHandler .GSel1.gOK.Click, AddressOf ActionOn_Gsel1_Ok_Click
            AddHandler .GSel1.gCancel.Click, AddressOf ActionOn_Gsel1_Cancel_Click
            AddHandler .GSel1.gOptions.Click, AddressOf ActionOn_Gsel1_Options_Click
            AddHandler .btnApply.Click, AddressOf ActionOn_Apply_Click
            AddHandler .btnOK.Click, AddressOf ActionOn_Ok_Click
            AddHandler .btnCancel.Click, AddressOf ActionOn_Cancel_Click
            AddHandler .Text1.GotFocus, AddressOf ActionOn_Text1_GotFocus
            AddHandler .Edit1.GotFocus, AddressOf ActionOn_Edit1_GotFocus
            AddHandler .Edit2.GotFocus, AddressOf ActionOn_Edit2_GotFocus
            AddHandler .Combo1.SelectedIndexChanged, AddressOf ActionOn_Combo1_SelectedIndexChanged
            AddHandler .Combo1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.DataGrid.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gInsert.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gEdit.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gDelete.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gOptions.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gOK.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gCancel.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Picfly1.GotFocus, AddressOf ActionDisableSpellChkr

        End With 'oRecommendations
    End Sub
    Private Sub FormatContainer()

        With oRecommendations
            .Visible = False

            .GSel1.HasOptions = True
            .GSel1.HasCustom = False

            'origHeight = .Height
            'origWidth = .Width
            '.origHeight = .ClientSize.Height
            '.origWidth = .ClientSize.Width
            '.Height = PPSMainForm.ClientRectangle.Height - SystemInformation.MenuHeight
            '.Width = PPSMainForm.ClientRectangle.Width
            '.Top = heightTitleBar + SystemInformation.MenuHeight + borderSize
            '.Left = 0

            'ResizeMe2(oRecommendations)


            CanInsertRecomendations = permitted("recommendations", "Insert")
            CanEditRecomendations = permitted("recommendations", "Update")
            CanDeleteRecomendations = permitted("recommendations", "Delete")


            If dsRecomendations.Tables(0).Rows(0)(10) > 0 _
            Or dsRecomendations.Tables(0).Rows(0)(11) > 0 _
            Or dsRecomendations.Tables(0).Rows(0)(12) > 0 _
            Or dsRecomendations.Tables(0).Rows(0)(18) > 0 Then '  if .dataray[max(1,.list.listindex),11]>0 or .dataray[max(1,.list.listindex),12]>0 or .dataray[max(1,.list.listindex),13]>0 or .dataray[max(1,.list.listindex),19]>0
                .GSel1.gOptions.Enabled = True
            Else
                .GSel1.gOptions.Enabled = False
            End If
            ' 0. recommendations.title,
            ' 1. recommendations.status,
            ' 2. rtype,
            'case when tobj_key>0 then rtrim(objectiv.objno)+' '+objectiv.progtitle 
            '     when sobj_key>0 then rtrim(servobj.objno)+' '+servobj.title 
            '     when recommendations.assisdev_key>0 then assisdev.devicetype 
            '     when recommendations.bhvpln_key>0 then rtrim(bhvplans.objno)+' '+bhvplans.title else ' ' end 
            ' 3. as number,
            ' 4. rtrim(staff.ffirst)+' '+staff.llast as staffull,
            ' 5. recommendations.discipline,
            ' 6. recommendations.asection_key, 
            ' 7. assessments.title, 
            ' 8. assessment_section_done.sectioname, 
            ' 9. Recommendations.staff_key, 
            '10. Recommendations.sobj_key, 
            '11. Recommendations.tobj_key, 
            '12. Recommendations.assisdev_key, 
            '13. Recommendations.goal_key, 
            '14. recommendations.accepted, 
            '15. recommendations.declined, 
            '16. recommendations.recommendation, 
            '17. recommendations.rationale, 
            '18. recommendations.bhvpln_key, 
            'case when recommendations.goal_key>0 then '" + refertogoal + ": '+goals.title 
            '     when recommendations.asection_key>0 then 'Assessment: '+assessments.title 
            '     when recommendations.bhvpln_key>0 then 'Behavior Plan: '+bhvplans.title else ' ' end 
            '19. as source, 
            '20. recommendations.recomend_key 
            .GSel1.DataGrid.DataSource = dsRecomendations
            .GSel1.DataGrid.DataMember = "Recomendations"
            Dim ts1 As New DataGridTableStyle
            ts1.MappingName = "Recomendations"
            Dim myDataCol As New DataGridTextBoxColumn

            FormatGsel("Recomendations", .GSel1)

            With ts1.GridColumnStyles
                ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(0)
                    .HeaderText = "Title"
                    .MappingName = "title"
                    .Width = 0.52 * oRecommendations.GSel1.DataGrid.Width
                    .NullText = String.Empty
                End With
                Dim myDataCol5 As New DataGridComboBoxColumn
                myDataCol5.ComboBox.Name = "StatusCombo"
                Dim z As Integer
                For z = 0 To StatusRay.GetUpperBound(0)
                    myDataCol5.ComboBox.Items.Add(StatusRay(z))
                Next
                myDataCol5.ComboBox.Height = (0.5 * myDataCol5.ComboBox.Height) + myDataCol5.ComboBox.Height
                myDataCol5.ComboBox.Width = 0.14 * oRecommendations.GSel1.DataGrid.Width
                ts1.GridColumnStyles.Add(myDataCol5)
                With .Item(1)
                    .HeaderText = "Status"
                    .MappingName = "status"
                    .Width = 0.15 * oRecommendations.GSel1.DataGrid.Width
                    .NullText = String.Empty
                End With
                Dim myDataCol6 As New DataGridComboBoxColumn
                myDataCol5.ComboBox.Name = "TypeCombo"
                For z = 0 To TypeRay.GetUpperBound(0)
                    myDataCol6.ComboBox.Items.Add(TypeRay(z))
                Next
                myDataCol5.ComboBox.Height = (0.5 * myDataCol5.ComboBox.Height) + myDataCol5.ComboBox.Height
                myDataCol5.ComboBox.Width = 0.14 * oRecommendations.GSel1.DataGrid.Width
                ts1.GridColumnStyles.Add(myDataCol6)
                With .Item(2)
                    .HeaderText = "Type"
                    .MappingName = "rtype"
                    .Width = 0.15 * oRecommendations.GSel1.DataGrid.Width
                    .NullText = String.Empty
                End With
                'case lower(trim(.dataray[max(1,.list.listindex),3]))$lower(refertotrain)
                '   .textbox4.rowsource = "objchoice"
                'case lower(trim(.dataray[max(1,.list.listindex),3]))$lower(refertoserv)
                '   .textbox4.rowsource = "servobjchoice"
                'case trim(.dataray[max(1,.list.listindex),3])="Assistive Device"
                '   .textbox4.rowsource = "assisdevchoice"
                'case trim(.dataray[max(1,.list.listindex),3])="Behavior Plan"
                '   .textbox4.rowsource = "behaviorplanchoice"
                'otherwise()
                '   .textbox4.rowsource = ""
                'endcase()

                Dim myDataCol7 As New DataGridComboBoxColumn
                myDataCol5.ComboBox.Name = "NumberCombo"
                myDataCol5.ComboBox.Height = (0.5 * myDataCol5.ComboBox.Height) + myDataCol5.ComboBox.Height
                myDataCol5.ComboBox.Width = 0.14 * oRecommendations.GSel1.DataGrid.Width
                ts1.GridColumnStyles.Add(myDataCol7)
                With .Item(3)
                    .HeaderText = "Number"
                    .MappingName = "number"
                    .Width = 0.15 * oRecommendations.GSel1.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts1.GridColumnStyles.Add(myDataCol)
                oRecommendations.GSel1.DataGrid.TableStyles.Add(ts1)
            End With
            .GSel1.DataGrid.CaptionVisible = False
            .GSel1.gInsert.Enabled = CanInsertRecomendations
            .GSel1.gEdit.Enabled = CanEditRecomendations
            .GSel1.gDelete.Enabled = CanDeleteRecomendations
            .GSel1.gInsert.Visible = True
            .GSel1.gEdit.Visible = True
            .GSel1.gDelete.Visible = True
            .GSel1.gOK.Visible = False
            .GSel1.gCancel.Visible = False
            .GSel1.DataGrid.ReadOnly = True
            .GSel1.DataGrid.AllowNavigation = True

            If dsRecomendations.Tables(0).Rows(0)(10) > 0 _
            Or dsRecomendations.Tables(0).Rows(0)(11) > 0 _
            Or dsRecomendations.Tables(0).Rows(0)(12) > 0 _
            Or dsRecomendations.Tables(0).Rows(0)(18) > 0 Then '  if .dataray[max(1,.list.listindex),11]>0 or .dataray[max(1,.list.listindex),12]>0 or .dataray[max(1,.list.listindex),13]>0 or .dataray[max(1,.list.listindex),19]>0
                .GSel1.gOptions.Enabled = True
            Else
                .GSel1.gOptions.Enabled = False
            End If
            ' 0. recommendations.title,
            ' 1. recommendations.status,
            ' 2. rtype,
            'case when tobj_key>0 then rtrim(objectiv.objno)+' '+objectiv.progtitle 
            '     when sobj_key>0 then rtrim(servobj.objno)+' '+servobj.title 
            '     when recommendations.assisdev_key>0 then assisdev.devicetype 
            '     when recommendations.bhvpln_key>0 then rtrim(bhvplans.objno)+' '+bhvplans.title else ' ' end 
            ' 3. as number,
            ' 4. rtrim(staff.ffirst)+' '+staff.llast as staffull,
            .Picfly1.DataBindings.Add("Text", dsRecomendations, "Recomendations.discipline") ' 5. recommendations.discipline,
            ' 6. recommendations.asection_key, 
            ' 7. assessments.title, 
            ' 8. assessment_section_done.sectioname, 
            ' 9. Recommendations.staff_key, 
            '10. Recommendations.sobj_key, 
            '11. Recommendations.tobj_key, 
            '12. Recommendations.assisdev_key, 
            '13. Recommendations.goal_key, 
            '14. recommendations.accepted, 
            '15. recommendations.declined, 
            .Edit1.DataBindings.Add("Text", dsRecomendations, "Recomendations.recommendation") '16. recommendations.recommendation, 
            .Edit1.DataBindings.Add("Text", dsRecomendations, "Recomendations.rationale") '17. recommendations.rationale, 
            '18. recommendations.bhvpln_key, 
            'case when recommendations.goal_key>0 then '" + refertogoal + ": '+goals.title 
            '     when recommendations.asection_key>0 then 'Assessment: '+assessments.title 
            '     when recommendations.bhvpln_key>0 then 'Behavior Plan: '+bhvplans.title else ' ' end 
            .Edit1.DataBindings.Add("Text", dsRecomendations, "Recomendations.source") '19. as source, 
            '20. recommendations.recomend_key 

            .Combo1.DataSource = AllStaffTable
            .Combo1.DisplayMember = "StaffName"
            .Combo1.ValueMember = "StaffKey"
        End With 'oRecommendations

        enabler(False)

    End Sub
    Private Sub StartRecommendationsTransaction()
        GetRecomendationsConnection()
        RecomendationsTrans = RecomendationsConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        RecomendationsCmd.Transaction = RecomendationsTrans
        RecomendationsTransCommitted = False
    End Sub
    Private Sub LoadRecomendations()
        If RecomendationsTransCommitted Then
            StartRecommendationsTransaction()
        End If
        If permitted("ASSISDEV", "SELECT") And permitted("BHVPLANS", "SELECT") And permitted("ASSESSMENTS", "SELECT") Then
            Dim tq As String
            If multibhvplans Then
                tq = "select recommendations.title,recommendations.status,rtype,case when tobj_key>0 then rtrim(objectiv.objno)+' '+objectiv.progtitle when sobj_key>0 then rtrim(servobj.objno)+' '+servobj.title when recommendations.assisdev_key>0 then assisdev."
                tq = tq + "devicetype when recommendations.bhvpln_key>0 then rtrim(bhvplans.objno)+' '+bhvplans.title else ' ' end as number,rtrim(staff.ffirst)+' '+staff.llast as staffull,recommendations.discipline,recommendations."
                tq = tq + "asection_key, assessments.title, assessment_section_done.sectioname, recommendations.staff_key, recommendations.sobj_key, recommendations.tobj_key, recommendations.assisdev_key, recommendations.goal_key, "
                tq = tq + "recommendations.accepted, recommendations.declined, recommendations.recommendation, recommendations.rationale, recommendations.bhvpln_key, case when recommendations.goal_key>0 then '" + ReferToGoal + ": '+goals.title when recommendations.asection_key>0 then "
                tq = tq + "'Assessment: '+assessments.title when recommendations.bhvpln_key>0 then 'Behavior Plan: '+bhvplans.title else ' ' end as source, recommendations.recomend_key from recommendations left outer join assessment_section_done on "
                tq = tq + "recommendations.asection_key=assessment_section_done.asection_key left outer join assessments_done on assessments_done.asmdone_key=assessment_section_done.asmdone_key left outer join assessments on assessments_done."
                tq = tq + "assessment_key=assessments.assessment_key left outer join staff on recommendations.staff_key=staff.staff_key left outer join goals on recommendations.goal_key=goals.goal_key left outer join objectiv on recommendations.tobj_key="
                tq = tq + "objectiv.obj_key left outer join servobj on recommendations.sobj_key=servobj.servobj_key left outer join bhvplans on recommendations.bhvpln_key=bhvplans.bhvpln_key left outer join assisdev on recommendations.assisdev_key=assisdev"
                tq = tq + ".assisdev_key join clients on recommendations.client_key=clients.client_key where recommendations.client_key=" + LTrim(Str(openclikey))
            Else
                tq = "select recommendations.title,recommendations.status,rtype,case when tobj_key>0 then rtrim(objectiv.objno)+' '+objectiv.progtitle when sobj_key>0 then rtrim(servobj.objno)+' '+servobj.title when recommendations.assisdev_key>0 then assisdev."
                tq = tq + "devicetype when recommendations.status='Behavior Plan' then rtrim(clients.behavobjno)+' '+clients.behavtitle else ' ' end as number,rtrim(staff.ffirst)+' '+staff.llast as staffull,recommendations.discipline,recommendations."
                tq = tq + "asection_key, assessments.title, assessment_section_done.sectioname, recommendations.staff_key, recommendations.sobj_key, recommendations.tobj_key, recommendations.assisdev_key, recommendations.goal_key, "
                tq = tq + "recommendations.accepted, recommendations.declined, recommendations.recommendation, recommendations.rationale, recommendations.bhvpln_key, case when recommendations.goal_key>0 then '" + ReferToGoal + ": '+goals.title when recommendations.asection_key>0 then "
                tq = tq + "'Assessment: '+assessments.title when recommendations.bhvpln_key>0 then 'Behavior Plan: '+bhvplans.title else ' ' end as source, recommendations.recomend_key from recommendations left outer join assessment_section_done on "
                tq = tq + "recommendations.asection_key=assessment_section_done.asection_key left outer join assessments_done on assessments_done.asmdone_key=assessment_section_done.asmdone_key left outer join assessments on assessments_done."
                tq = tq + "assessment_key=assessments.assessment_key left outer join staff on recommendations.staff_key=staff.staff_key left outer join goals on recommendations.goal_key=goals.goal_key left outer join objectiv on recommendations.tobj_key="
                tq = tq + "objectiv.obj_key left outer join servobj on recommendations.sobj_key=servobj.servobj_key left outer join bhvplans on recommendations.bhvpln_key=bhvplans.bhvpln_key left outer join assisdev on recommendations.assisdev_key=assisdev"
                tq = tq + ".assisdev_key join clients on recommendations.client_key=clients.client_key where recommendations.client_key=" + LTrim(Str(openclikey))
            End If

            ' 0. recommendations.title,
            ' 1. recommendations.status,
            ' 2. rtype,
            'case when tobj_key>0 then rtrim(objectiv.objno)+' '+objectiv.progtitle 
            '     when sobj_key>0 then rtrim(servobj.objno)+' '+servobj.title 
            '     when recommendations.assisdev_key>0 then assisdev.devicetype 
            '     when recommendations.bhvpln_key>0 then rtrim(bhvplans.objno)+' '+bhvplans.title else ' ' end 
            ' 3. as number,
            ' 4. rtrim(staff.ffirst)+' '+staff.llast as staffull,
            ' 5. recommendations.discipline,
            ' 6. recommendations.asection_key, 
            ' 7. assessments.title, 
            ' 8. assessment_section_done.sectioname, 
            ' 9. Recommendations.staff_key, 
            '10. Recommendations.sobj_key, 
            '11. Recommendations.tobj_key, 
            '12. Recommendations.assisdev_key, 
            '13. Recommendations.goal_key, 
            '14. recommendations.accepted, 
            '15. recommendations.declined, 
            '16. recommendations.recommendation, 
            '17. recommendations.rationale, 
            '18. recommendations.bhvpln_key, 
            'case when recommendations.goal_key>0 then '" + refertogoal + ": '+goals.title 
            '     when recommendations.asection_key>0 then 'Assessment: '+assessments.title 
            '     when recommendations.bhvpln_key>0 then 'Behavior Plan: '+bhvplans.title else ' ' end 
            '19. as source, 
            '20. recommendations.recomend_key 

            Try
                RecomendationsCmd.CommandText = tq
                daRecomendations.SelectCommand = RecomendationsCmd
                Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daRecomendations)
                daRecomendations.Fill(dsRecomendations, "Recomendations")
                Try
                    daRecomendations.InsertCommand = cb.GetInsertCommand()
                Catch ex2 As Exception
                    MsgBox("Unable to create Insert Command - Recomendations :" + ex2.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                End Try
                Try
                    daRecomendations.UpdateCommand = cb.GetUpdateCommand
                Catch ex2 As Exception
                    MsgBox("Unable to create Update Command - Recomendations :" + ex2.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                End Try
                Try
                    daRecomendations.DeleteCommand = cb.GetDeleteCommand
                Catch ex2 As Exception
                    MsgBox("Unable to create Delete Command - Recomendations :" + ex2.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                End Try

            Catch ex As Exception
                MsgBox("Error: Unable to access CarePlanLib table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select CarePlanLib")
            End Try
        Else
            MsgBox("Select rights are required for tables ASSISDEV, BHVPLANS, and ASSESSMENTS.  Please contact your System Administrator and verify that you have these rights.", MsgBoxStyle.OkOnly, "Insuficient Rights")
        End If
    End Sub
    Private Function GetRecomendationsConnection() As OdbcConnection
        Try
            RecomendationsConnection.Open()
            RecomendationsCmd = RecomendationsConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Recomendations Connection")
        End Try
        Return RecomendationsConnection
    End Function
    Private Sub MakeRays()
        StatusRay(0) = "Draft"
        StatusRay(1) = "Declined"
        StatusRay(2) = "Current"
        StatusRay(3) = "Completed"
        StatusRay(4) = "Ongoing"
        StatusRay(5) = "Future"
        TypeRay(0) = ReferToTrain
        TypeRay(1) = ReferToServ
        TypeRay(2) = "Assistive Device"
        TypeRay(3) = "Behavior Plan"
        TypeRay(4) = "Approach/Strategy"
        TypeRay(5) = "Risk Factor"
        TypeRay(6) = "Alert"
        TypeRay(7) = ""

        AllStaffTable.Columns.Add("StaffName")
        AllStaffTable.Columns.Add("StaffKey")
        Dim r As Integer
        For r = 0 To allStaff.GetUpperBound(0)
            AllStaffTable.Rows.Add(New Object() {allStaff(r).StaffName, allStaff(r).StaffKey})
        Next

        If Not StuffConnectionOpen Then
            GetStuffConnection()
            StuffConnectionOpen = True
        Else
            dsStuff.Clear()
        End If


        Dim tq As String = "select rtrim(servobj.objno)+' '+rtrim(servobj.title) as objtitle,objno,title,servobj_key from servobj where plan_key<=0 and completed='01/01/1900' and client_key=" + openclikey.ToString.Trim
        '0. rtrim(servobj.objno)+' '+rtrim(servobj.title) as objtitle,
        '1. objno, 
        '2. title, 
        '3. servobj_key()
        Try
            StuffCmd.CommandText = tq
            daStuff.SelectCommand = StuffCmd
            daStuff.Fill(dsStuff, "servobj")
            If dsStuff.Tables("servobj").Rows.Count > 0 Then
                ReDim allservobj(dsStuff.Tables("servobj").Rows.Count - 1)
                Dim z As Integer = 0
                Dim TableRow As DataRow
                For Each TableRow In dsStuff.Tables("servobj").Rows
                    allservobj(z).ObjTitle = TableRow("objtitle").trim
                    allservobj(z).ObjNo = TableRow("objno").Trim
                    allservobj(z).Title = TableRow("title").Trim
                    allservobj(z).ServObj_key = TableRow("servobj_key").ToString.Trim
                    allservobj(z).nServObj_key = TableRow("servobj_key")
                    z = z + 1
                Next
            Else
                ReDim allservobj(0)
                allservobj(0).ObjTitle = ""
                allservobj(0).ObjNo = ""
                allservobj(0).Title = ""
                allservobj(0).ServObj_key = ""
                allservobj(0).nServObj_key = -9
            End If
        Catch ex As Exception
            MsgBox("Error: Unable to access servobj table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select servobj")
            ReDim allservobj(0)
            allservobj(0).ObjTitle = ""
            allservobj(0).ObjNo = ""
            allservobj(0).Title = ""
            allservobj(0).ServObj_key = ""
            allservobj(0).nServObj_key = -9
        End Try

        tq = "select objno,servobj_key from servobj where plan_key<=0 and client_key=" + openclikey.ToString.Trim
        '0. objno,
        '1. servobj_key
        Try
            StuffCmd.CommandText = tq
            daStuff.SelectCommand = StuffCmd
            daStuff.Fill(dsStuff, "servobj2")
            If dsStuff.Tables("servobj2").Rows.Count > 0 Then
                ReDim allservobj2(dsStuff.Tables("servobj2").Rows.Count - 1)
                Dim z As Integer = 0
                Dim TableRow As DataRow
                For Each TableRow In dsStuff.Tables("servobj2").Rows
                    allservobj2(z).ObjNo = TableRow("objno").Trim
                    allservobj2(z).ServObj_key = TableRow("servobj_key").ToString.Trim
                    allservobj2(z).nServObj_key = TableRow("servobj_key")
                    z = z + 1
                Next
            Else
                ReDim allservobj2(0)
                allservobj2(0).ObjNo = ""
                allservobj2(0).ServObj_key = ""
                allservobj2(0).nServObj_key = -9
            End If
        Catch ex As Exception
            MsgBox("Error: Unable to access servobj table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select servobj")
            ReDim allservobj2(0)
            allservobj2(0).ObjNo = ""
            allservobj2(0).ServObj_key = ""
            allservobj2(0).nServObj_key = -9
        End Try


        tq = "select rtrim(objectiv.objno)+' '+rtrim(objectiv.progtitle) as tobjtitle,objno,progtitle,obj_key from objectiv where completed='01/01/1900' and is_current=1 and client_key=" + openclikey.ToString.Trim
        '0. rtrim(objectiv.objno)+' '+rtrim(objectiv.progtitle) as tobjtitle,
        '1. objno, 
        '2. progtitle, 
        '3. obj_key
        Try
            StuffCmd.CommandText = tq
            daStuff.SelectCommand = StuffCmd
            daStuff.Fill(dsStuff, "tobj")
            If dsStuff.Tables("tobj").Rows.Count > 0 Then
                ReDim alltobj(dsStuff.Tables("tobj").Rows.Count - 1)
                Dim z As Integer = 0
                Dim TableRow As DataRow
                For Each TableRow In dsStuff.Tables("tobj").Rows
                    alltobj(z).TObjTitle = TableRow("tobjtitle").trim
                    alltobj(z).ObjNo = TableRow("objno").Trim
                    alltobj(z).ProgTitle = TableRow("progtitle").Trim
                    alltobj(z).Obj_key = TableRow("obj_key").ToString.Trim
                    alltobj(z).nObj_key = TableRow("obj_key")
                    z = z + 1
                Next
            Else
                ReDim alltobj(0)
                alltobj(0).TObjTitle = ""
                alltobj(0).ObjNo = ""
                alltobj(0).ProgTitle = ""
                alltobj(0).Obj_key = ""
                alltobj(0).nObj_key = -9
            End If
        Catch ex As Exception
            MsgBox("Error: Unable to access objectiv table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select objectiv")
            ReDim alltobj(0)
            alltobj(0).TObjTitle = ""
            alltobj(0).ObjNo = ""
            alltobj(0).ProgTitle = ""
            alltobj(0).Obj_key = ""
            alltobj(0).nObj_key = -9
        End Try


        tq = "select objno,obj_key from objectiv where client_key=" + openclikey.ToString.Trim
        '0. objno,
        '1. obj_key 
        Try
            StuffCmd.CommandText = tq
            daStuff.SelectCommand = StuffCmd
            daStuff.Fill(dsStuff, "tobj2")
            If dsStuff.Tables("tobj2").Rows.Count > 0 Then
                ReDim alltobj2(dsStuff.Tables("tobj2").Rows.Count - 1)
                Dim z As Integer = 0
                Dim TableRow As DataRow
                For Each TableRow In dsStuff.Tables("tobj2").Rows
                    alltobj2(z).ObjNo = TableRow("objno").Trim
                    alltobj2(z).Obj_key = TableRow("obj_key").ToString.Trim
                    alltobj2(z).nObj_key = TableRow("obj_key")
                    z = z + 1
                Next
            Else
                ReDim alltobj2(0)
                alltobj2(0).ObjNo = ""
                alltobj2(0).Obj_key = ""
                alltobj2(0).nObj_key = -9
            End If
        Catch ex As Exception
            MsgBox("Error: Unable to access objectiv table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select objectiv")
            ReDim alltobj2(0)
            alltobj2(0).ObjNo = ""
            alltobj2(0).Obj_key = ""
            alltobj2(0).nObj_key = -9
        End Try

        tq = "select devicetype,assisdev_key from assisdev where client_key=" + openclikey.ToString.Trim + "order by devicetype"
        '0. devicetype,
        '1. assisdev_key
        Try
            StuffCmd.CommandText = tq
            daStuff.SelectCommand = StuffCmd
            daStuff.Fill(dsStuff, "assisdev")
            If dsStuff.Tables("assisdev").Rows.Count > 0 Then
                ReDim allassisdev(dsStuff.Tables("assisdev").Rows.Count - 1)
                Dim z As Integer = 0
                Dim TableRow As DataRow
                For Each TableRow In dsStuff.Tables("assisdev").Rows
                    allassisdev(z).DeviceType = TableRow("devicetype").trim
                    allassisdev(z).AssisDev_key = TableRow("assisdev_key").ToString.Trim
                    allassisdev(z).nAssisDev_key = TableRow("assisdev_key")
                    z = z + 1
                Next
            Else
                ReDim allassisdev(0)
                allassisdev(0).DeviceType = ""
                allassisdev(0).AssisDev_key = ""
                allassisdev(0).nAssisDev_key = -9
            End If
        Catch ex As Exception
            MsgBox("Error: Unable to access assisdev table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select assisdev")
            ReDim allassisdev(0)
            allassisdev(0).DeviceType = ""
            allassisdev(0).AssisDev_key = ""
            allassisdev(0).nAssisDev_key = -9
        End Try

        behaviorplantitle(0) = ""
        behaviorplanchoice(0) = ""

        tq = "select behavobjno,behavtitle from clients where client_key=" + openclikey.ToString.Trim
        '0. behavobjno,
        '1. behavtitle
        Try
            StuffCmd.CommandText = tq
            daStuff.SelectCommand = StuffCmd
            daStuff.Fill(dsStuff, "bplan")
            If dsStuff.Tables("bplan").Rows.Count > 0 Then
                Dim TableRow As DataRow
                For Each TableRow In dsStuff.Tables("bplan").Rows
                    behaviorplantitle(0) = TableRow("behavobjno").Trim + " " + TableRow("behavtitle").trim
                    behaviorplanchoice(0) = TableRow("behavobjno").Trim + " " + TableRow("behavtitle").trim
                Next
            End If
        Catch ex As Exception
            MsgBox("Error: Unable to access clients table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select clients")
        End Try

        If multibhvplans Then
            'gaff=.f.
            'holderr=on("error")
            'on Error gaff=.t.
            tq = "select objno,title, bhvpln_key from bhvplans where client_key=" + openclikey.ToString.Trim
            '0. objno,
            '1. title, 
            '2. bhvpln_key
            Try
                StuffCmd.CommandText = tq
                daStuff.SelectCommand = StuffCmd
                daStuff.Fill(dsStuff, "phvplan")
                If dsStuff.Tables("phvplan").Rows.Count > 0 Then
                    ReDim Preserve behaviorplanchoice(dsStuff.Tables("phvplan").Rows.Count + 1)
                    ReDim Preserve behaviorplantitle(dsStuff.Tables("phvplan").Rows.Count + 1)
                    ReDim Preserve behaviorplankey(dsStuff.Tables("phvplan").Rows.Count + 1)
                    Dim TableRow As DataRow
                    Dim z As Integer
                    For Each TableRow In dsStuff.Tables("phvplan").Rows
                        If Not TableRow("objno").Trim + " " + TableRow("title").trim = behaviorplantitle(0) Then
                            behaviorplantitle(z) = TableRow("objno").Trim + " " + TableRow("title").trim
                            behaviorplanchoice(z) = TableRow("objno").Trim + " " + TableRow("title").trim
                            behaviorplankey(z) = TableRow("bhvpln_key").ToString.Trim
                            z = z + 1
                        Else
                            behaviorplankey(1) = TableRow("bhvpln_key").ToString.Trim
                        End If
                    Next
                End If
            Catch ex As Exception
                MsgBox("Error: Unable to access bhvplans table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select bhvplans")
                'wc = timedmessage("You do not have sufficient privigles to select from the BHVPLANS table!  Please contact your System Administrator")
            End Try

            behaviorplanchoice(behaviorplanchoice.GetUpperBound(0) - 1) = "Create"
            behaviorplanchoice(behaviorplanchoice.GetUpperBound(0)) = "None"
        End If

        Dim k As Integer
        ReDim servobjchoice(allservobj.GetUpperBound(0) + 2)
        For k = 0 To allservobj.GetUpperBound(0)
            servobjchoice(k) = allservobj(k).ObjTitle
        Next
        servobjchoice(servobjchoice.GetUpperBound(0) - 1) = "Create"
        servobjchoice(servobjchoice.GetUpperBound(0)) = "None"

        Dim objchoice(alltobj.GetUpperBound(0) + 2)
        For k = 0 To alltobj.GetUpperBound(0)
            objchoice(k) = alltobj(k).ProgTitle
        Next
        objchoice(objchoice.GetUpperBound(0) - 1) = "Create"
        objchoice(objchoice.GetUpperBound(0)) = "None"

        Dim assisdevchoice(allassisdev.GetUpperBound(0) + 2)
        For k = 0 To allassisdev.GetUpperBound(0)
            assisdevchoice(k) = allassisdev(k).DeviceType
        Next
        assisdevchoice(assisdevchoice.GetUpperBound(0) - 1) = "Create"
        assisdevchoice(assisdevchoice.GetUpperBound(0)) = "None"

        Try
            tq = "select item from piklist where fieldd='DISCIPLINE '"
            StuffCmd.CommandText = tq
            daStuff.SelectCommand = StuffCmd
            daStuff.Fill(dsStuff, "discipline")
            If dsStuff.Tables("discipline").Rows.Count > 0 Then
                Dim TableRow As DataRow
                ReDim DisciplineRay(dsStuff.Tables("discipline").Rows.Count - 1)
                Dim I As Integer = 0
                For Each TableRow In dsStuff.Tables("discipline").Rows
                    DisciplineRay(I) = TableRow("item").trim
                    I = I + 1
                Next
                For I = 0 To DisciplineRay.GetUpperBound(0)
                    oRecommendations.Picfly1.Items.Add(DisciplineRay(I))
                Next
            End If
        Catch ex As Exception
            MsgBox("Error: Unable to select form Piklist there fieldd = DISCIPLINE : " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Piklist")
        End Try

    End Sub
    Private Function GetStuffConnection() As OdbcConnection
        Try
            StuffConnection.Open()
            StuffCmd = StuffConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Stuff Connection")
        End Try
        Return StuffConnection
    End Function
    Private Sub enabler(ByVal param As Boolean)
        Dim ctrl As Control
        Dim childCtrl As Control
        With oRecommendations
            If param Then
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
                .Edit1.ReadOnly = True
                .Edit2.ReadOnly = True
                .Edit1.BackColor = DisabledBackColor
                .Edit2.BackColor = DisabledBackColor
                .Edit1.ForeColor = DisabledForeColor
                .Edit2.ForeColor = DisabledForeColor
                For Each ctrl In .Gsel1.DataGrid.Controls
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
                    '    If dsRecommend.Tables("Recommend").Rows(Me.DataGrid2.CurrentRowIndex)(2).tolower.indexof(refertotrain.ToLower) > 0 Then 'lower(trim(.dataray(max(1,.list.listindex),3)))$lower(refertotrain)
                    '        'DirectCast(ctrl, ComboBox).DataSource = objchoice
                    '        DirectCast(ctrl, ComboBox).Items.Clear()
                    '        For z = 0 To objchoice.GetUpperBound(0)
                    '            DirectCast(ctrl, ComboBox).Items.Add(objchoice(z))
                    '        Next
                    '        For z = 0 To objchoice.GetUpperBound(0)
                    '            If dsRecommend.Tables("Recommend").Rows(Me.DataGrid2.CurrentRowIndex)(3).tolower = objchoice(z).tolower Then
                    '                DirectCast(ctrl, ComboBox).SelectedIndex = z
                    '                Exit For
                    '            End If
                    '        Next
                    '    ElseIf dsRecommend.Tables("Recommend").Rows(Me.DataGrid2.CurrentRowIndex)(2).tolower.indexof(refertoserv.ToLower) > 0 Then 'lower(trim(.dataray(max(1,.list.listindex),3)))$lower(refertoserv)
                    '        'DirectCast(ctrl, ComboBox).DataSource = servobjchoice
                    '        DirectCast(ctrl, ComboBox).Items.Clear()
                    '        For z = 0 To servobjchoice.GetUpperBound(0)
                    '            DirectCast(ctrl, ComboBox).Items.Add(servobjchoice(z))
                    '        Next
                    '        For z = 0 To servobjchoice.GetUpperBound(0)
                    '            If dsRecommend.Tables("Recommend").Rows(Me.DataGrid2.CurrentRowIndex)(3).tolower = servobjchoice(z).tolower Then
                    '                DirectCast(ctrl, ComboBox).SelectedIndex = z
                    '                Exit For
                    '            End If
                    '        Next
                    '    ElseIf dsRecommend.Tables("Recommend").Rows(Me.DataGrid2.CurrentRowIndex)(2).trim.tolower = "training" Then '.indexof(refertotrain.ToLower) > 0 Then 'lower(trim(.dataray(max(1,.list.listindex),3)))$lower(refertotrain)
                    '        'DirectCast(ctrl, ComboBox).DataSource = objchoice
                    '        DirectCast(ctrl, ComboBox).Items.Clear()
                    '        For z = 0 To objchoice.GetUpperBound(0)
                    '            DirectCast(ctrl, ComboBox).Items.Add(objchoice(z))
                    '        Next
                    '        For z = 0 To objchoice.GetUpperBound(0)
                    '            If dsRecommend.Tables("Recommend").Rows(Me.DataGrid2.CurrentRowIndex)(3).tolower = objchoice(z).tolower Then
                    '                DirectCast(ctrl, ComboBox).SelectedIndex = z
                    '                Exit For
                    '            End If
                    '        Next
                    '    ElseIf dsRecommend.Tables("Recommend").Rows(Me.DataGrid2.CurrentRowIndex)(2).trim.tolower = "service" Then '.indexof(refertoserv.ToLower) > 0 Then 'lower(trim(.dataray(max(1,.list.listindex),3)))$lower(refertoserv)
                    '        'DirectCast(ctrl, ComboBox).DataSource = servobjchoice
                    '        DirectCast(ctrl, ComboBox).Items.Clear()
                    '        For z = 0 To servobjchoice.GetUpperBound(0)
                    '            DirectCast(ctrl, ComboBox).Items.Add(servobjchoice(z))
                    '        Next
                    '        For z = 0 To servobjchoice.GetUpperBound(0)
                    '            If dsRecommend.Tables("Recommend").Rows(Me.DataGrid2.CurrentRowIndex)(3).tolower = servobjchoice(z).tolower Then
                    '                DirectCast(ctrl, ComboBox).SelectedIndex = z
                    '                Exit For
                    '            End If
                    '        Next
                    '    ElseIf dsRecommend.Tables("Recommend").Rows(Me.DataGrid2.CurrentRowIndex)(2) = "Assistive Device" Then
                    '        'DirectCast(ctrl, ComboBox).DataSource = assisdevchoice
                    '        DirectCast(ctrl, ComboBox).Items.Clear()
                    '        For z = 0 To assisdevchoice.GetUpperBound(0)
                    '            DirectCast(ctrl, ComboBox).Items.Add(assisdevchoice(z))
                    '        Next
                    '        For z = 0 To assisdevchoice.GetUpperBound(0)
                    '            If dsRecommend.Tables("Recommend").Rows(Me.DataGrid2.CurrentRowIndex)(3).tolower = assisdevchoice(z).tolower Then
                    '                DirectCast(ctrl, ComboBox).SelectedIndex = z
                    '                Exit For
                    '            End If
                    '        Next
                    '    ElseIf dsRecommend.Tables("Recommend").Rows(Me.DataGrid2.CurrentRowIndex)(2) = "Behavior Plan" Then
                    '        'DirectCast(ctrl, ComboBox).DataSource = behaviorplanchoice
                    '        DirectCast(ctrl, ComboBox).Items.Clear()
                    '        For z = 0 To behaviorplanchoice.GetUpperBound(0)
                    '            DirectCast(ctrl, ComboBox).Items.Add(behaviorplanchoice(z))
                    '        Next
                    '        For z = 0 To behaviorplanchoice.GetUpperBound(0)
                    '            If dsRecommend.Tables("Recommend").Rows(Me.DataGrid2.CurrentRowIndex)(3).tolower = behaviorplanchoice(z).tolower Then
                    '                DirectCast(ctrl, ComboBox).SelectedIndex = z
                    '                Exit For
                    '            End If
                    '        Next
                    '        'Else
                    '        '    DirectCast(ctrl, ComboBox).DataSource = ""
                    '    End If
                    'End If
                Next
            Else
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
                .Edit1.ReadOnly = True
                .Edit2.ReadOnly = True
                .Edit1.BackColor = DisabledBackColor
                .Edit2.BackColor = DisabledBackColor
                .Edit1.ForeColor = DisabledForeColor
                .Edit2.ForeColor = DisabledForeColor
            End If
        End With
    End Sub

    Friend Sub ActionOn_Gsel1_DataGrid_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs)

        Dim ctrl As Control
        Dim z As Integer

        With oRecommendations
            For Each ctrl In .GSel1.DataGrid.Controls
                'myDataCol10.ComboBox.DataSource = StatusRay
                If ctrl.Name = "StatusCombo" Then '1
                    For z = 0 To StatusRay.GetUpperBound(0)
                        If dsRecomendations.Tables("Recomendations").Rows(.GSel1.DataGrid.CurrentRowIndex)(1).tolower.trim = StatusRay(z).ToLower.Trim Then
                            DirectCast(ctrl, ComboBox).SelectedIndex = z
                            Exit For
                        End If
                    Next
                ElseIf ctrl.Name = "TypeCombo" Then '2
                    'myDataCol11.ComboBox.DataSource = rtyperay
                    For z = 0 To TypeRay.GetUpperBound(0)
                        If dsRecomendations.Tables("Recomendations").Rows(.GSel1.DataGrid.CurrentRowIndex)(2).tolower.trim = TypeRay(z).ToLower.Trim _
                        Or TypeRay(z).ToLower.IndexOf(dsRecomendations.Tables("Recomendations").Rows(.GSel1.DataGrid.CurrentRowIndex)(2).tolower.trim) >= 0 _
                        Then
                            DirectCast(ctrl, ComboBox).SelectedIndex = z
                            Exit For
                        End If
                    Next
                ElseIf ctrl.Name = "NumberCombo" Then
                    If dsRecomendations.Tables("Recomendations").Rows(.GSel1.DataGrid.CurrentRowIndex)(2).tolower.indexof(ReferToTrain.ToLower) >= 0 Then 'lower(trim(.dataray(max(1,.list.listindex),3)))$lower(refertotrain)
                        'DirectCast(ctrl, ComboBox).DataSource = objchoice
                        DirectCast(ctrl, ComboBox).Items.Clear()
                        For z = 0 To objchoice.GetUpperBound(0)
                            DirectCast(ctrl, ComboBox).Items.Add(objchoice(z))
                        Next
                        For z = 0 To objchoice.GetUpperBound(0)
                            If dsRecomendations.Tables("Recomendations").Rows(.GSel1.DataGrid.CurrentRowIndex)(3).tolower = objchoice(z).ToLower Then
                                DirectCast(ctrl, ComboBox).SelectedIndex = z
                                Exit For
                            End If
                        Next
                    ElseIf dsRecomendations.Tables("Recomendations").Rows(.GSel1.DataGrid.CurrentRowIndex)(2).tolower.indexof(ReferToServ.ToLower) >= 0 Then 'lower(trim(.dataray(max(1,.list.listindex),3)))$lower(refertoserv)
                        'DirectCast(ctrl, ComboBox).DataSource = servobjchoice
                        DirectCast(ctrl, ComboBox).Items.Clear()
                        For z = 0 To servobjchoice.GetUpperBound(0)
                            DirectCast(ctrl, ComboBox).Items.Add(servobjchoice(z))
                        Next
                        For z = 0 To servobjchoice.GetUpperBound(0)
                            If dsRecomendations.Tables("Recomendations").Rows(.GSel1.DataGrid.CurrentRowIndex)(3).tolower.trim = servobjchoice(z).ToLower.Trim Then
                                DirectCast(ctrl, ComboBox).SelectedIndex = z
                                Exit For
                            End If
                        Next
                    ElseIf dsRecomendations.Tables("Recomendations").Rows(.GSel1.DataGrid.CurrentRowIndex)(2).trim.tolower = "training" Then '.indexof(refertotrain.ToLower) > 0 Then 'lower(trim(.dataray(max(1,.list.listindex),3)))$lower(refertotrain)
                        'DirectCast(ctrl, ComboBox).DataSource = objchoice
                        DirectCast(ctrl, ComboBox).Items.Clear()
                        For z = 0 To objchoice.GetUpperBound(0)
                            DirectCast(ctrl, ComboBox).Items.Add(objchoice(z))
                        Next
                        For z = 0 To objchoice.GetUpperBound(0)
                            If dsRecomendations.Tables("Recomendations").Rows(.GSel1.DataGrid.CurrentRowIndex)(3).tolower.trim = objchoice(z).ToLower.Trim Then
                                DirectCast(ctrl, ComboBox).SelectedIndex = z
                                Exit For
                            End If
                        Next
                    ElseIf dsRecomendations.Tables("Recomendations").Rows(.GSel1.DataGrid.CurrentRowIndex)(2).trim.tolower = "service" Then '.indexof(refertoserv.ToLower) > 0 Then 'lower(trim(.dataray(max(1,.list.listindex),3)))$lower(refertoserv)
                        'DirectCast(ctrl, ComboBox).DataSource = servobjchoice
                        DirectCast(ctrl, ComboBox).Items.Clear()
                        For z = 0 To servobjchoice.GetUpperBound(0)
                            DirectCast(ctrl, ComboBox).Items.Add(servobjchoice(z))
                        Next
                        For z = 0 To servobjchoice.GetUpperBound(0)
                            If dsRecomendations.Tables("Recomendations").Rows(.GSel1.DataGrid.CurrentRowIndex)(3).tolower.trim = servobjchoice(z).ToLower.Trim Then
                                DirectCast(ctrl, ComboBox).SelectedIndex = z
                                Exit For
                            End If
                        Next
                    ElseIf dsRecomendations.Tables("Recomendations").Rows(.GSel1.DataGrid.CurrentRowIndex)(2).trim = "Assistive Device" Then
                        'DirectCast(ctrl, ComboBox).DataSource = assisdevchoice
                        DirectCast(ctrl, ComboBox).Items.Clear()
                        For z = 0 To assisdevchoice.GetUpperBound(0)
                            DirectCast(ctrl, ComboBox).Items.Add(assisdevchoice(z))
                        Next
                        For z = 0 To assisdevchoice.GetUpperBound(0)
                            If dsRecomendations.Tables("Recomendations").Rows(.GSel1.DataGrid.CurrentRowIndex)(3).tolower.trim = assisdevchoice(z).ToLower.Trim Then
                                DirectCast(ctrl, ComboBox).SelectedIndex = z
                                Exit For
                            End If
                        Next
                    ElseIf dsRecomendations.Tables("Recomendations").Rows(.GSel1.DataGrid.CurrentRowIndex)(2).trim = "Behavior Plan" Then
                        'DirectCast(ctrl, ComboBox).DataSource = behaviorplanchoice
                        DirectCast(ctrl, ComboBox).Items.Clear()
                        For z = 0 To behaviorplanchoice.GetUpperBound(0)
                            DirectCast(ctrl, ComboBox).Items.Add(behaviorplanchoice(z))
                        Next
                        For z = 0 To behaviorplanchoice.GetUpperBound(0)
                            If dsRecomendations.Tables("Recomendations").Rows(.GSel1.DataGrid.CurrentRowIndex)(3).tolower.trim = behaviorplanchoice(z).ToLower.Trim Then
                                DirectCast(ctrl, ComboBox).SelectedIndex = z
                                Exit For
                            End If
                        Next
                        'Else
                        '    DirectCast(ctrl, ComboBox).DataSource = ""
                    End If
                End If
            Next
            If dsRecomendations.Tables(0).Rows(IIf(.GSel1.DataGrid.CurrentRowIndex >= 0, .GSel1.DataGrid.CurrentRowIndex, 0))(10) > 0 _
            Or dsRecomendations.Tables(0).Rows(IIf(.GSel1.DataGrid.CurrentRowIndex >= 0, .GSel1.DataGrid.CurrentRowIndex, 0))(11) > 0 _
            Or dsRecomendations.Tables(0).Rows(IIf(.GSel1.DataGrid.CurrentRowIndex >= 0, .GSel1.DataGrid.CurrentRowIndex, 0))(12) > 0 _
            Or dsRecomendations.Tables(0).Rows(IIf(.GSel1.DataGrid.CurrentRowIndex >= 0, .GSel1.DataGrid.CurrentRowIndex, 0))(18) > 0 Then '  if .dataray[max(1,.list.listindex),11]>0 or .dataray[max(1,.list.listindex),12]>0 or .dataray[max(1,.list.listindex),13]>0 or .dataray[max(1,.list.listindex),19]>0
                .GSel1.gOptions.Enabled = True
            Else
                .GSel1.gOptions.Enabled = False
            End If
        End With 'oRecommendations

    End Sub 'ActionOnDataGrid1_CurrentCellChanged

    Friend Sub ActionOn_Gsel1_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oRecommendations
            InEdit = False
            .GSel1.DataGrid.ReadOnly = False
            .GSel1.DataGrid.AllowNavigation = True
            .GSel1.DataGrid.Enabled = True
            Try
                .BindingContext(dsRecomendations.Tables("Recomendations")).EndCurrentEdit()
                .BindingContext(dsRecomendations.Tables("Recomendations")).Position = .BindingContext(dsRecomendations.Tables("Recomendations")).Count - 1
                .BindingContext(dsRecomendations.Tables("Recomendations")).AddNew()
                .BindingContext(dsRecomendations.Tables("Recomendations")).Position = .BindingContext(dsRecomendations.Tables("Recomendations")).Count - 1
                Dim NewRowDex As Integer = .BindingContext(dsRecomendations.Tables("Recomendations")).Position
                ' 0. recommendations.title,
                ' 1. recommendations.status,
                ' 2. rtype,
                'case when tobj_key>0 then rtrim(objectiv.objno)+' '+objectiv.progtitle 
                '     when sobj_key>0 then rtrim(servobj.objno)+' '+servobj.title 
                '     when recommendations.assisdev_key>0 then assisdev.devicetype 
                '     when recommendations.bhvpln_key>0 then rtrim(bhvplans.objno)+' '+bhvplans.title else ' ' end 
                ' 3. as number,
                ' 4. rtrim(staff.ffirst)+' '+staff.llast as staffull,
                ' 5. recommendations.discipline,
                ' 6. recommendations.asection_key, 
                ' 7. assessments.title, 
                ' 8. assessment_section_done.sectioname, 
                ' 9. Recommendations.staff_key, 
                '10. Recommendations.sobj_key, 
                '11. Recommendations.tobj_key, 
                '12. Recommendations.assisdev_key, 
                '13. Recommendations.goal_key, 
                '14. recommendations.accepted, 
                '15. recommendations.declined, 
                '16. recommendations.recommendation, 
                '17. recommendations.rationale, 
                '18. recommendations.bhvpln_key, 
                'case when recommendations.goal_key>0 then '" + refertogoal + ": '+goals.title 
                '     when recommendations.asection_key>0 then 'Assessment: '+assessments.title 
                '     when recommendations.bhvpln_key>0 then 'Behavior Plan: '+bhvplans.title else ' ' end 
                '19. as source, 
                '20. recommendations.recomend_key 
                dsRecomendations.Tables(0).Rows(NewRowDex)(0) = ""
                dsRecomendations.Tables(0).Rows(NewRowDex)(1) = ""
                dsRecomendations.Tables(0).Rows(NewRowDex)(2) = ""
                dsRecomendations.Tables(0).Rows(NewRowDex)(3) = ""
                dsRecomendations.Tables(0).Rows(NewRowDex)(4) = ""
                dsRecomendations.Tables(0).Rows(NewRowDex)(5) = ""
                dsRecomendations.Tables(0).Rows(NewRowDex)(6) = 0
                dsRecomendations.Tables(0).Rows(NewRowDex)(7) = ""
                dsRecomendations.Tables(0).Rows(NewRowDex)(8) = ""
                dsRecomendations.Tables(0).Rows(NewRowDex)(9) = 0
                dsRecomendations.Tables(0).Rows(NewRowDex)(10) = 0
                dsRecomendations.Tables(0).Rows(NewRowDex)(11) = 0
                dsRecomendations.Tables(0).Rows(NewRowDex)(12) = 0
                dsRecomendations.Tables(0).Rows(NewRowDex)(13) = 0
                dsRecomendations.Tables(0).Rows(NewRowDex)(14) = False
                dsRecomendations.Tables(0).Rows(NewRowDex)(15) = False
                dsRecomendations.Tables(0).Rows(NewRowDex)(16) = ""
                dsRecomendations.Tables(0).Rows(NewRowDex)(17) = ""
                dsRecomendations.Tables(0).Rows(NewRowDex)(18) = 0
                dsRecomendations.Tables(0).Rows(NewRowDex)(19) = ""
                dsRecomendations.Tables(0).Rows(NewRowDex)(20) = -1

                .GSel1.DataGrid.CurrentRowIndex = .BindingContext(dsRecomendations.Tables("Recomendations")).Count - 1
                .GSel1.DataGrid.Refresh()
                .Refresh()
                dsRecomendations.Tables("Recomendations").Rows(.GSel1.DataGrid.CurrentRowIndex)(20) = GetaKey("recommendations")
            Catch ex As Exception
                MsgBox("Error encountered trying to add a new row to the Recomendations dataset - " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            .GSel1.DataGrid.ReadOnly = False
            .GSel1.DataGrid.AllowNavigation = False
            .GSel1.DataGrid.Enabled = True
            .GSel1.gDelete.Enabled = False
            .GSel1.gDelete.Visible = False
            .GSel1.gEdit.Visible = False
            .GSel1.gInsert.Visible = False
            .GSel1.gOK.Visible = True
            .GSel1.gCancel.Visible = True
        End With 'oRecommendations

        enabler(True)

    End Sub 'ActionOn_g1Insert_Click

    Friend Sub ActionOn_Gsel1_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oRecommendations
            dsRecomendations.Tables("Recomendations").Rows(.GSel1.DataGrid.CurrentRowIndex).BeginEdit()
            .GSel1.DataGrid.ReadOnly = False
            .GSel1.DataGrid.AllowNavigation = False
            .GSel1.DataGrid.Enabled = True
            InEdit = True
            .GSel1.gDelete.Enabled = False
            .GSel1.gDelete.Visible = False
            .GSel1.gEdit.Visible = False
            .GSel1.gInsert.Visible = False
            .GSel1.gOK.Visible = True
            .GSel1.gCancel.Visible = True
        End With 'oRecommendations

        enabler(True)

    End Sub 'ActionOn_g1Edit_Click

    Friend Sub ActionOn_Gsel1_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oRecommendations
            .BindingContext(dsRecomendations.Tables("Recomendations")).RemoveAt(.GSel1.DataGrid.CurrentRowIndex)
            dsRecomendations.Tables("Recomendations").Rows(.GSel1.DataGrid.CurrentRowIndex).EndEdit()
            daRecomendations.Update(dsRecomendations.Tables("Recomendations"))
        End With 'oRecommendations

    End Sub 'ActionOn_g1Delete_Click

    Friend Sub ActionOn_Gsel1_Ok_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oRecommendations
            If "" <> dsRecomendations.Tables("Recomendations").Rows(.GSel1.DataGrid.CurrentRowIndex)(0).trim _
            Or "" <> dsRecomendations.Tables("Recomendations").Rows(.GSel1.DataGrid.CurrentRowIndex)(1).trim Then
                dsRecomendations.Tables("Recomendations").Rows(.GSel1.DataGrid.CurrentRowIndex).EndEdit()
                Try
                    daRecomendations.Update(dsRecomendations.Tables("Recomendations"))
                Catch ex As Exception
                    MsgBox("Unable to save changes - " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                End Try
                InEdit = False
                .GSel1.gDelete.Enabled = CanDeleteRecomendations
                .GSel1.gInsert.Enabled = CanInsertRecomendations
                .GSel1.gEdit.Enabled = CanEditRecomendations
                .GSel1.gDelete.Visible = True
                .GSel1.gEdit.Visible = True
                .GSel1.gInsert.Visible = True
                .GSel1.gOK.Visible = False
                .GSel1.gCancel.Visible = False
            Else
                Dim usersaid As MsgBoxResult
                usersaid = MsgBox("We cannot add a blank record.  Click OK to try again.  Click Cancel to abandon.", MsgBoxStyle.Exclamation + MsgBoxStyle.OkCancel)
                If usersaid = vbCancel Then
                    ActionOn_Gsel1_Cancel_Click(sender, e)
                End If
            End If
        End With 'oRecommendations

        enabler(False)

    End Sub 'ActionOn_g1Ok_Click

    Friend Sub ActionOn_Gsel1_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oRecommendations
            .BindingContext(dsRecomendations.Tables("Recomendations")).CancelCurrentEdit()
            If InEdit Then
                dsRecomendations.Tables("Recomendations").Rows(.GSel1.DataGrid.CurrentRowIndex).CancelEdit()
                dsRecomendations.Tables("Recomendations").Rows(.GSel1.DataGrid.CurrentRowIndex).RejectChanges()
            Else
                .BindingContext(dsRecomendations.Tables("Recomendations")).RemoveAt(.GSel1.DataGrid.CurrentRowIndex)
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel1.DataGrid.DataSource, .GSel1.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel1.DataGrid.Refresh()
            InEdit = False
            .GSel1.gDelete.Enabled = CanDeleteRecomendations
            .GSel1.gInsert.Enabled = CanInsertRecomendations
            .GSel1.gEdit.Enabled = CanEditRecomendations
            .GSel1.gDelete.Visible = True
            .GSel1.gEdit.Visible = True
            .GSel1.gInsert.Visible = True
            .GSel1.gOK.Visible = False
            .GSel1.gCancel.Visible = False
        End With 'oRecommendations

        enabler(False)

    End Sub 'ActionOn_g1Cancel_Click

    Friend Sub ActionOn_Gsel1_Options_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        past = False
        fromgoals = False
        fromassess = False
        fromrec = True
        observe = True

        With oRecommendations
            If dsRecomendations.Tables(0).Rows(IIf(.GSel1.DataGrid.CurrentRowIndex >= 0, .GSel1.DataGrid.CurrentRowIndex, 0))(2).tolower.trim.indexof(ReferToTrain) >= 0 Then 'if lower(trim(.dataray[max(1,.list.listindex),3]))$lower(refertotrain)
                MsgBox("In cusBehaviorRecommendations, ActionOn_Gsel1_Options_click:  Need to instianciate the container TrainObj", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Developer TODO")
                'Dim TrainObjForm As TrainObj
                'TrainObjForm.ShowDialog()
                'do form trainobj
            ElseIf dsRecomendations.Tables(0).Rows(IIf(.GSel1.DataGrid.CurrentRowIndex >= 0, .GSel1.DataGrid.CurrentRowIndex, 0))(2).tolower.trim.indexof(ReferToServ) >= 0 Then 'lower(trim(.dataray[max(1,.list.listindex),3]))$lower(refertoserv)
                MsgBox("In cusBehaviorRecommendations, ActionOn_Gsel1_Options_click:  Need to instianciate the container ServObj", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Developer TODO")
                'Dim ServObjForm As ServObj
                'ServObjForm.ShowDialog()
                'do form servobj2
            ElseIf dsRecomendations.Tables(0).Rows(IIf(.GSel1.DataGrid.CurrentRowIndex >= 0, .GSel1.DataGrid.CurrentRowIndex, 0))(2).trim = "Assistive" Then '    elseif trim(.dataray[max(1,.list.listindex),3])="Assistive"
                MsgBox("In cusBehaviorRecommendations, ActionOn_Gsel1_Options_click:  Need to instianciate the container CliScres", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Developer TODO")
                'Dim CliScresForm As CliScres
                'CliScresForm.ShowDialog()
                'do form cliscres2 with 14
            ElseIf dsRecomendations.Tables(0).Rows(IIf(.GSel1.DataGrid.CurrentRowIndex >= 0, .GSel1.DataGrid.CurrentRowIndex, 0))(2).trim = "Behavior" Then '    elseif trim(.dataray[max(1,.list.listindex),3])="Behavior"
                MsgBox("This screen is not yet hooked up to Behavior Plans", MsgBoxStyle.Information + MsgBoxStyle.OkOnly)
                'If multibhvplans Then
                '    Dim BHVplanForm As bhvplan.bhvplan2
                '    BHVplanForm.showdialog()
                '    'do form bhvplan2 with .f., .dataray[.list.listindex,19]
                'Else
                '    Dim BHVplanForm As bhvplan.bhvplan
                '    BHVplanForm.showdialog()
                '    'do form bhvplan
                'End If
            End If
        End With 'oRecommendations

    End Sub 'ActionOn_g1Options_Click

    Friend Sub ActionOn_Apply_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        Try
            oRecommendations.BindingContext(dsRecomendations.Tables("Recomendations")).EndCurrentEdit()
            daRecomendations.Update(dsRecomendations.Tables("Recomendations"))
        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        Try
            RecomendationsTrans.Commit()
            RecomendationsTransCommitted = True
        Catch ex As Exception
            MsgBox("Unable to save Recomendations changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        dsRecomendations.Tables("Recomendations").Rows(oRecommendations.GSel1.DataGrid.CurrentRowIndex).AcceptChanges()

        dropconn(RecomendationsConnection)
        dsRecomendations.Clear()
        LoadRecomendations()

    End Sub 'ActionOnApplyClick

    Friend Sub ActionOn_Ok_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        Try
            oRecommendations.BindingContext(dsRecomendations.Tables("Recomendations")).EndCurrentEdit()
            daRecomendations.Update(dsRecomendations.Tables("Recomendations"))
        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        Try
            RecomendationsTrans.Commit()
            RecomendationsTransCommitted = True
        Catch ex As Exception
            MsgBox("Unable to save Recomendations changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        dsRecomendations.Tables("Recomendations").Rows(oRecommendations.GSel1.DataGrid.CurrentRowIndex).AcceptChanges()

    End Sub 'ActionOnOkClick

    Friend Sub ActionOn_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)
        'Canceling = True
        RecomendationsTrans.Rollback()
        dsRecomendations.Clear()
        dsRecomendations.Dispose()
        dsRecomendations = Nothing
        daRecomendations.Dispose()
        daRecomendations = Nothing

    End Sub 'ActionOnCancelClick

    Friend Sub ActionOn_Text1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oRecommendations
            TextToCheck = .Text1.Text
            ControlBeingChecked = .Text1
            .btnSpellChkr.Enabled = True
        End With 'oRecommendations

    End Sub 'ActionOnText1_GotFocus

    Friend Sub ActionOn_Edit1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oRecommendations
            TextToCheck = .Edit1.Text
            ControlBeingChecked = .Edit1
            .btnSpellChkr.Enabled = True
        End With 'oRecommendations

    End Sub 'ActionOnEdit1_GotFocus

    Friend Sub ActionOn_Edit2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oRecommendations
            TextToCheck = .Edit2.Text
            ControlBeingChecked = .Edit2
            .btnSpellChkr.Enabled = True
        End With 'oRecommendations

    End Sub 'ActionOnEdit2_GotFocus

    Friend Sub ActionDisableSpellChkr(ByVal sender As Object, ByVal e As System.EventArgs)

        oRecommendations.btnSpellChkr.Enabled = False

    End Sub 'ActionDisableSpellChkr

    Friend Sub ActionOn_Combo1_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        dsRecomendations.Tables(0).Rows(oRecommendations.GSel1.DataGrid.CurrentRowIndex)(9) = _
            oRecommendations.Combo1.ValueMember

    End Sub 'ActionOnCombo1_SelectedIndexChanged

End Class
' 0. recommendations.title,
' 1. recommendations.status,
' 2. rtype,
' 5. recommendations.discipline,
' 9. Recommendations.staff_key, 
'10. Recommendations.sobj_key, 
'11. Recommendations.tobj_key, 
'12. Recommendations.assisdev_key, 
'13. Recommendations.goal_key, 
'14. recommendations.accepted, 
'15. recommendations.declined, 
'16. recommendations.recommendation, 
'17. recommendations.rationale, 
'18. recommendations.bhvpln_key, 
'20. recommendations.recomend_key 
