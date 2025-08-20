Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection
Public Class cusBehaviorRecomend

    'Inherits gForm.gForm
    Friend origHeight As Integer
    Friend origWidth As Integer
    Friend MouseIsDown = 0
    Friend daRecommend As New OdbcDataAdapter
    Friend dsRecommend As New DataSet
    Friend inedit As Boolean
    Private RecommendConnection As New OdbcConnection(strconn)
    Private RecommendCmd As OdbcCommand
    Dim RecommendTrans As OdbcTransaction
    Friend RecommendTransCommitted As Boolean
    Friend AllStaffTable As New DataTable
    Friend StatusRay(5)
    Friend TypeRay(6)
    Friend servobjchoice(0)
    Friend objchoice(0)
    Friend assisdevchoice(0)
    Friend allservobj(0, 3)
    Friend allservobj2(0, 1)
    Friend alltobj(0, 3)
    Friend alltobj2(0, 1)
    Friend allassisdev(0, 1)
    Friend behaviorplanchoice(0)
    Friend behaviorplantitle(0)
    Friend behaviorplankey(0)
    Friend bpdex As Integer

    Friend Sub ActionOnRecomend_Load(ByVal sender As System.Object, ByVal e As System.EventArgs)

        RecommendForm = PPSmain.Recomend

        RecommendTransCommitted = True
        With RecommendForm
            origHeight = .Height
            origWidth = .Width
            .origHeight = .ClientSize.Height
            .origWidth = .ClientSize.Width
            .Height = PPSMainForm.ClientRectangle.Height - SystemInformation.MenuHeight
            .Width = PPSMainForm.ClientRectangle.Width
            .Top = heightTitleBar + SystemInformation.MenuHeight + borderSize
            .Left = 0

            ResizeMe2(RecommendForm)

            AllStaffTable.Columns.Add("StaffName")
            AllStaffTable.Columns.Add("StaffKey")
            Dim r As Integer
            For r = 0 To allStaff.GetUpperBound(0)
                AllStaffTable.Rows.Add(New Object() {allStaff(r).StaffName, allStaff(r).StaffKey})
            Next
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

            LoadRecommendations()
            makerays()

            .DataGrid1.DataSource = dsRecommend
            .DataGrid1.DataMember = "Recommend"
            '.columncontrols[1]="TextBox"
            '.columncontrols[2]="ComboBox"
            '.columncontrols[3]="rtrRecommendnservcombo"
            '.columncontrols[4]="rnumberbox"
            Dim myDataCol1 As New DataGridTextBoxColumn
            Dim myDataCol2 As New DataGridComboBoxColumn
            Dim myDataCol3 As New DataGridComboBoxColumn
            'Dim myDataCol4 As New DataGridNumericUpDown
            Dim myDataCol4 As New DataGridComboBoxColumn
            Dim myLastCol As New DataGridTextBoxColumn

            Dim ts1 As New DataGridTableStyle
            ts1.PreferredRowHeight = 24
            ts1.MappingName = "Recommend"
            With ts1.GridColumnStyles
                ts1.GridColumnStyles.Add(myDataCol1)
                With .Item(0)
                    .HeaderText = "Title"
                    .MappingName = "title"
                    .Width = 0.3 * RecommendForm.DataGrid1.Width
                    .NullText = String.Empty
                End With

                Dim z As Integer
                For z = 0 To StatusRay.GetUpperBound(0)
                    myDataCol2.ComboBox.Items.Add(StatusRay(z))
                Next
                myDataCol2.ComboBox.Name = "Status"
                myDataCol2.ComboBox.Height = (0.5 * myDataCol2.ComboBox.Height) + myDataCol2.ComboBox.Height
                myDataCol2.ComboBox.Width = 0.15 * RecommendForm.DataGrid1.Width
                ts1.GridColumnStyles.Add(myDataCol2)
                With .Item(1)
                    .HeaderText = "Status"
                    .MappingName = "status"
                    .Width = 0.17 * RecommendForm.DataGrid1.Width
                    .NullText = String.Empty
                End With

                For z = 0 To TypeRay.GetUpperBound(0)
                    myDataCol3.ComboBox.Items.Add(TypeRay(z))
                Next
                myDataCol3.ComboBox.Name = "Type"
                myDataCol3.ComboBox.Height = (0.5 * myDataCol3.ComboBox.Height) + myDataCol3.ComboBox.Height
                myDataCol3.ComboBox.Width = 0.15 * RecommendForm.DataGrid1.Width
                ts1.GridColumnStyles.Add(myDataCol3)
                With .Item(2)
                    .HeaderText = "Type"
                    .MappingName = "rtype"
                    .Width = 0.17 * RecommendForm.DataGrid1.Width  '120
                    .NullText = String.Empty
                End With

                myDataCol4.ComboBox.Name = "Number"
                myDataCol4.ComboBox.Height = (0.5 * myDataCol3.ComboBox.Height) + myDataCol3.ComboBox.Height
                myDataCol4.ComboBox.Width = 0.25 * RecommendForm.DataGrid1.Width
                ts1.GridColumnStyles.Add(myDataCol4)
                With .Item(0)
                    .HeaderText = "Number"
                    .MappingName = "number"
                    .Width = 0.27 * RecommendForm.DataGrid1.Width
                    .NullText = String.Empty
                End With
                ts1.GridColumnStyles.Add(myLastCol)
                RecommendForm.DataGrid1.TableStyles.Add(ts1)
            End With

            .DataGrid1.CaptionVisible = False
            .g1Insert.Width = .DataGrid1.Width * 0.33
            .g1Insert.Left = .DataGrid1.Left
            .g1Edit.Left = .g1Insert.Left + .g1Insert.Width
            .g1Edit.Width = .DataGrid1.Width * 0.33
            .g1Delete.Width = .DataGrid1.Width * 0.33
            .g1Delete.Left = .g1Edit.Left + .g1Edit.Width
            .g1Ok.Width = .DataGrid1.Width * 0.5
            .g1Ok.Left = .DataGrid1.Left
            .g1Cancel.Width = .DataGrid1.Width * 0.5
            .g1Cancel.Left = .g1Ok.Left + .g1Ok.Width
            .g1Ok.Visible = False
            .g1Cancel.Visible = False

            ' 0. recommendations.title,
            ' 1. recommendations.status,
            ' 2. rtype,
            ' 3. as number,
            ' 4. rtrim(staff.ffirst)+' '+staff.llast as staffull,
            ' 5. recommendations.discipline,
            ' 6. recommendations.asection_key, 
            ' 7. assessments.atitle, 
            ' 8. assessment_section_done.sectioname, 
            ' 9. recommendations.staff_key, 
            '10. recommendations.sobj_key, 
            '11. recommendations.tobj_key, 
            '12. recommendations.assisdev_key, 
            '13. recommendations.goal_key,
            '14. recommendations.accepted, 
            '15. recommendations.declined, 
            .HTextBox2.DataBindings.Add("Text", dsRecommend, "Recommend.recommendation") '16. recommendations.recommendation, 
            .HTextBox3.DataBindings.Add("Text", dsRecommend, "Recommend.rationale") '17. recommendations.rationale, 
            '18. recommendations.bhvpln_key, 
            .HTextBox1.DataBindings.Add("Text", dsRecommend, "Recommend.source") '19. as source, 
            '20. recommendations.recomend_key
        End With 'RecommendForm

        SetDataSource()

    End Sub 'ActionOnRecomend_Load

    Private Sub LoadRecommendations()
        If RecommendTransCommitted Then
            GetRecommendConnection()
            RecommendTrans = RecommendConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
            RecommendCmd.Transaction = RecommendTrans
            RecommendTransCommitted = False
        End If
        Dim tq As String
        ' 0. recommendations.title,
        ' 1. recommendations.status,
        ' 2. rtype,
        '       case when tobj_key>0 then rtrim(objectiv.objno)+' '+objectiv.progtitle 
        '       when sobj_key>0 then rtrim(servobj.objno)+' '+servobj.title 
        '       when recommendations.assisdev_key>0 then assisdev.devicetype 
        '       when recommendations.bhvpln_key>0 then rtrim(bhvplans.objno)+' '+bhvplans.title 
        '       else ' ' end 
        ' 3. as number,
        ' 4. rtrim(staff.ffirst)+' '+staff.llast as staffull,
        ' 5. recommendations.discipline,
        ' 6. recommendations.asection_key, 
        ' 7. assessments.title as atitle, 
        ' 8. assessment_section_done.sectioname, 
        ' 9. recommendations.staff_key, 
        '10. recommendations.sobj_key, 
        '11. recommendations.tobj_key, 
        '12. recommendations.assisdev_key, 
        '13. recommendations.goal_key,
        '14. recommendations.accepted, 
        '15. recommendations.declined, 
        '16. recommendations.recommendation, 
        '17. recommendations.rationale, 
        '18. recommendations.bhvpln_key, 
        '       case when recommendations.goal_key>0 then '" + refertogoal + ": '+goals.title 
        '       when recommendations.asection_key>0 then 'Assessment: '+assessments.title 
        '       when recommendations.bhvpln_key>0 then 'Behavior Plan: '+bhvplans.title else ' ' end
        '19. as source, 
        '20. recommendations.recomend_key
        If permitted("ASSISDEV", "SELECT") And permitted("BHVPLANS", "SELECT") And permitted("ASSESSMENTS", "SELECT") Then
            If multibhvplans Then
                tq = "select recommendations.title,recommendations.status,rtype,case when tobj_key>0 then rtrim(objectiv.objno)+' '+objectiv.progtitle when sobj_key>0 then rtrim(servobj.objno)+' '+servobj.title when recommendations.assisdev_key>0 then assisdev."
                tq = tq + "devicetype when recommendations.bhvpln_key>0 then rtrim(bhvplans.objno)+' '+bhvplans.title else ' ' end as number,rtrim(staff.ffirst)+' '+staff.llast as staffull,recommendations.discipline,recommendations."
                tq = tq + "asection_key, assessments.title as atitle, assessment_section_done.sectioname, recommendations.staff_key, recommendations.sobj_key, recommendations.tobj_key, recommendations.assisdev_key, recommendations.goal_key, "
                tq = tq + "recommendations.accepted, recommendations.declined, recommendations.recommendation, recommendations.rationale, recommendations.bhvpln_key, case when recommendations.goal_key>0 then '" + ReferToGoal + ": '+goals.title when recommendations.asection_key>0 then "
                tq = tq + "'Assessment: '+assessments.title when recommendations.bhvpln_key>0 then 'Behavior Plan: '+bhvplans.title else ' ' end as source, recommendations.recomend_key from recommendations left outer join assessment_section_done on "
                tq = tq + "recommendations.asection_key=assessment_section_done.asection_key left outer join assessments_done on assessments_done.asmdone_key=assessment_section_done.asmdone_key left outer join assessments on assessments_done."
                tq = tq + "assessment_key=assessments.assessment_key left outer join staff on recommendations.staff_key=staff.staff_key left outer join goals on recommendations.goal_key=goals.goal_key left outer join objectiv on recommendations.tobj_key="
                tq = tq + "objectiv.obj_key left outer join servobj on recommendations.sobj_key=servobj.servobj_key left outer join bhvplans on recommendations.bhvpln_key=bhvplans.bhvpln_key left outer join assisdev on recommendations.assisdev_key=assisdev"
                tq = tq + ".assisdev_key join clients on recommendations.client_key=clients.client_key where recommendations.client_key=" + openclikey.ToString.Trim
            Else
                tq = "select recommendations.title,recommendations.status,rtype,case when tobj_key>0 then rtrim(objectiv.objno)+' '+objectiv.progtitle when sobj_key>0 then rtrim(servobj.objno)+' '+servobj.title when recommendations.assisdev_key>0 then assisdev."
                tq = tq + "devicetype when recommendations.status='Behavior Plan' then rtrim(clients.behavobjno)+' '+clients.behavtitle else ' ' end as number,rtrim(staff.ffirst)+' '+staff.llast as staffull,recommendations.discipline,recommendations."
                tq = tq + "asection_key, assessments.title as atitle, assessment_section_done.sectioname, recommendations.staff_key, recommendations.sobj_key, recommendations.tobj_key, recommendations.assisdev_key, recommendations.goal_key, "
                tq = tq + "recommendations.accepted, recommendations.declined, recommendations.recommendation, recommendations.rationale, recommendations.bhvpln_key, case when recommendations.goal_key>0 then '" + ReferToGoal + ": '+goals.title when recommendations.asection_key>0 then "
                tq = tq + "'Assessment: '+assessments.title when recommendations.bhvpln_key>0 then 'Behavior Plan: '+bhvplans.title else ' ' end as source, recommendations.recomend_key from recommendations left outer join assessment_section_done on "
                tq = tq + "recommendations.asection_key=assessment_section_done.asection_key left outer join assessments_done on assessments_done.asmdone_key=assessment_section_done.asmdone_key left outer join assessments on assessments_done."
                tq = tq + "assessment_key=assessments.assessment_key left outer join staff on recommendations.staff_key=staff.staff_key left outer join goals on recommendations.goal_key=goals.goal_key left outer join objectiv on recommendations.tobj_key="
                tq = tq + "objectiv.obj_key left outer join servobj on recommendations.sobj_key=servobj.servobj_key left outer join bhvplans on recommendations.bhvpln_key=bhvplans.bhvpln_key left outer join assisdev on recommendations.assisdev_key=assisdev"
                tq = tq + ".assisdev_key join clients on recommendations.client_key=clients.client_key where recommendations.client_key=" + openclikey.ToString.Trim
            End If

            Try
                RecommendCmd.CommandText = tq
                daRecommend.SelectCommand = RecommendCmd
                Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daRecommend)
                daRecommend.Fill(dsRecommend, "Recommend")
                daRecommend.InsertCommand = cb.GetInsertCommand()
                Try
                    daRecommend.UpdateCommand = cb.GetUpdateCommand()
                Catch ex As Exception
                    tq = "UPDATE RECOMMENDATIONS SET title=?, status=?, rtype=?, discipline=?, staff_key=?, sobj_key=?, tobj_key=?, assisdev_key=?, goal_key=?, accepted=?, declined=?, recommendation=?, rationale=?, bhvpln_key=? "
                    tq = tq + "WHERE  recomend_key  = ?"
                    daRecommend.UpdateCommand = New OdbcCommand(tq, RecommendConnection)
                    ' 0. TITLE,
                    daRecommend.UpdateCommand.Parameters.Add("@TITLE", OdbcType.Char)
                    daRecommend.UpdateCommand.Parameters(0).SourceColumn = "TITLE"
                    ' 1. STATUS,
                    daRecommend.UpdateCommand.Parameters.Add("@STATUS", OdbcType.Char)
                    daRecommend.UpdateCommand.Parameters(1).SourceColumn = "STATUS"
                    ' 2. RTYPE,
                    daRecommend.UpdateCommand.Parameters.Add("@RTYPE", OdbcType.Char)
                    daRecommend.UpdateCommand.Parameters(2).SourceColumn = "RTYPE"
                    ' 5. DISCIPLINE,
                    daRecommend.UpdateCommand.Parameters.Add("@DISCIPLINE", OdbcType.Char)
                    daRecommend.UpdateCommand.Parameters(3).SourceColumn = "DISCIPLINE"
                    ' 9. STAFF_KEY, 
                    daRecommend.UpdateCommand.Parameters.Add("@STAFF_KEY", OdbcType.Int)
                    daRecommend.UpdateCommand.Parameters(4).SourceColumn = "STAFF_KEY"
                    '10. SOBJ_KEY, 
                    daRecommend.UpdateCommand.Parameters.Add("@SOBJ_KEY", OdbcType.Int)
                    daRecommend.UpdateCommand.Parameters(5).SourceColumn = "SOBJ_KEY"
                    '11. TOBJ_KEY, 
                    daRecommend.UpdateCommand.Parameters.Add("@TOBJ_KEY", OdbcType.Int)
                    daRecommend.UpdateCommand.Parameters(6).SourceColumn = "TOBJ_KEY"
                    '12. ASSISDEV_KEY, 
                    daRecommend.UpdateCommand.Parameters.Add("@ASSISDEV_KEY", OdbcType.Int)
                    daRecommend.UpdateCommand.Parameters(7).SourceColumn = "ASSISDEV_KEY"
                    '13. GOAL_KEY,
                    daRecommend.UpdateCommand.Parameters.Add("@GOAL_KEY", OdbcType.Int)
                    daRecommend.UpdateCommand.Parameters(8).SourceColumn = "GOAL_KEY"
                    '14. ACCEPTED, 
                    daRecommend.UpdateCommand.Parameters.Add("@ACCEPTED", OdbcType.Bit)
                    daRecommend.UpdateCommand.Parameters(9).SourceColumn = "ACCEPTED"
                    '15. DECLINED, 
                    daRecommend.UpdateCommand.Parameters.Add("@DECLINED", OdbcType.Bit)
                    daRecommend.UpdateCommand.Parameters(10).SourceColumn = "DECLINED"
                    '16. RECOMMENDATION, 
                    daRecommend.UpdateCommand.Parameters.Add("@RECOMMENDATION", OdbcType.Text)
                    daRecommend.UpdateCommand.Parameters(11).SourceColumn = "RECOMMENDATION"
                    '17. RATIONALE, 
                    daRecommend.UpdateCommand.Parameters.Add("@RATIONALE", OdbcType.Text)
                    daRecommend.UpdateCommand.Parameters(12).SourceColumn = "RATIONALE"
                    '18. BHVPLN_KEY, 
                    daRecommend.UpdateCommand.Parameters.Add("@BHVPLN_KEY", OdbcType.Int)
                    daRecommend.UpdateCommand.Parameters(13).SourceColumn = "BHVPLN_KEY"
                    '20. RECOMEND_KEY  
                    daRecommend.UpdateCommand.Parameters.Add("@RECOMEND_KEY", OdbcType.Int)
                    daRecommend.UpdateCommand.Parameters(14).SourceColumn = "RECOMEND_KEY"
                    daRecommend.UpdateCommand.Transaction = daRecommend.InsertCommand.Transaction
                End Try
                Try
                    daRecommend.DeleteCommand = cb.GetDeleteCommand()
                Catch ex As Exception
                    daRecommend.DeleteCommand = New OdbcCommand("DELETE RECOMMENDATIONS WHERE RECOMEND_KEY = ?", RecommendConnection)
                    daRecommend.DeleteCommand.Parameters.Add("@RECOMEND_KEY", OdbcType.Int)
                    daRecommend.DeleteCommand.Parameters(0).Value = "RECOMEND_KEY"
                    daRecommend.DeleteCommand.Transaction = daRecommend.InsertCommand.Transaction
                End Try
            Catch ex As Exception
                MsgBox("Error: Unable to access Recommend table for Client_key = " & openclikey.ToString.Trim & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Recommend")
            End Try

            RecommendForm.g1Insert.Enabled = permitted("RECOMMENDATIONS", "Insert")
            RecommendForm.g1Edit.Enabled = permitted("RECOMMENDATIONS", "Update")
            RecommendForm.g1Delete.Enabled = permitted("RECOMMENDATIONS", "Delete")
        Else
            MsgBox("Select rights are required for tables ASSISDEV, BHVPLANS, and ASSESSMENTS.  Please contact your System Administrator and verify that you have these rights.", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
        End If

    End Sub
    Private Function GetRecommendConnection()
        Try
            RecommendConnection.Open()
            RecommendCmd = RecommendConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return RecommendConnection
    End Function
    Private Sub SetDataSource()
        'For z = 0 To StatusRay.GetUpperBound(0)
        '    myDataCol2.ComboBox.Items.Add(StatusRay(z))
        'Next
        'myDataCol2.ComboBox.Name = "Status"
        'For z = 0 To TypeRay.GetUpperBound(0)
        '    myDataCol3.ComboBox.Items.Add(TypeRay(z))
        'Next
        'myDataCol3.ComboBox.Name = "Type"

        'myDataCol4.ComboBox.Name = "Number"
        ' 1. recommendations.status,
        ' 2. rtype,
        ' 3. as number,
        Dim currdex As Integer
        Dim ctrl As Control

        With RecommendForm
            If .DataGrid1.CurrentRowIndex < 0 Then
                currdex = 0
            Else
                currdex = .DataGrid1.CurrentRowIndex
            End If
            Dim z As Integer
            For Each ctrl In .DataGrid1.Controls
                'myDataCol10.ComboBox.DataSource = StatusRay
                If ctrl.Name = "Status" Then '1
                    For z = 0 To StatusRay.GetUpperBound(0)
                        If dsRecommend.Tables(0).Rows(currdex)(1).tolower.trim = StatusRay(z).ToLower.Trim Then
                            DirectCast(ctrl, ComboBox).SelectedIndex = z
                            Exit For
                        End If
                    Next
                ElseIf ctrl.Name = "Type" Then '2
                    'myDataCol11.ComboBox.DataSource = typeray
                    For z = 0 To TypeRay.GetUpperBound(0)
                        If dsRecommend.Tables(0).Rows(currdex)(2).tolower.trim = TypeRay(z).tolower.trim _
                        Or TypeRay(z).tolower.indexof(dsRecommend.Tables(0).Rows(currdex)(2).tolower.trim) >= 0 _
                        Then
                            DirectCast(ctrl, ComboBox).SelectedIndex = z
                            Exit For
                        End If
                    Next
                ElseIf ctrl.Name = "Number" Then
                    If dsRecommend.Tables(0).Rows(currdex)(2).tolower.indexof(ReferToTrain.ToLower) >= 0 Then
                        DirectCast(ctrl, ComboBox).Items.Clear()
                        For z = 0 To objchoice.GetUpperBound(0)
                            DirectCast(ctrl, ComboBox).Items.Add(objchoice(z))
                        Next
                        For z = 0 To objchoice.GetUpperBound(0)
                            If dsRecommend.Tables("Recommend").Rows(.DataGrid1.CurrentRowIndex)(3).tolower = objchoice(z).tolower Then
                                DirectCast(ctrl, ComboBox).SelectedIndex = z
                                Exit For
                            End If
                        Next
                    ElseIf dsRecommend.Tables("Recommend").Rows(.DataGrid1.CurrentRowIndex)(2).tolower.indexof(ReferToServ.ToLower) >= 0 Then 'lower(trim(.dataray(max(1,.list.listindex),3)))$lower(refertoserv)
                        'DirectCast(ctrl, ComboBox).DataSource = servobjchoice
                        DirectCast(ctrl, ComboBox).Items.Clear()
                        For z = 0 To servobjchoice.GetUpperBound(0)
                            DirectCast(ctrl, ComboBox).Items.Add(servobjchoice(z))
                        Next
                        For z = 0 To servobjchoice.GetUpperBound(0)
                            If dsRecommend.Tables("Recommend").Rows(.DataGrid1.CurrentRowIndex)(3).tolower.trim = servobjchoice(z).tolower.trim Then
                                DirectCast(ctrl, ComboBox).SelectedIndex = z
                                Exit For
                            End If
                        Next
                    ElseIf dsRecommend.Tables("Recommend").Rows(.DataGrid1.CurrentRowIndex)(2).trim.tolower = "training" Then '.indexof(refertotrain.ToLower) > 0 Then 'lower(trim(.dataray(max(1,.list.listindex),3)))$lower(refertotrain)
                        'DirectCast(ctrl, ComboBox).DataSource = objchoice
                        DirectCast(ctrl, ComboBox).Items.Clear()
                        For z = 0 To objchoice.GetUpperBound(0)
                            DirectCast(ctrl, ComboBox).Items.Add(objchoice(z))
                        Next
                        For z = 0 To objchoice.GetUpperBound(0)
                            If dsRecommend.Tables("Recommend").Rows(.DataGrid1.CurrentRowIndex)(3).tolower.trim = objchoice(z).tolower.trim Then
                                DirectCast(ctrl, ComboBox).SelectedIndex = z
                                Exit For
                            End If
                        Next
                    ElseIf dsRecommend.Tables("Recommend").Rows(.DataGrid1.CurrentRowIndex)(2).trim.tolower = "service" Then '.indexof(refertoserv.ToLower) > 0 Then 'lower(trim(.dataray(max(1,.list.listindex),3)))$lower(refertoserv)
                        'DirectCast(ctrl, ComboBox).DataSource = servobjchoice
                        DirectCast(ctrl, ComboBox).Items.Clear()
                        For z = 0 To servobjchoice.GetUpperBound(0)
                            DirectCast(ctrl, ComboBox).Items.Add(servobjchoice(z))
                        Next
                        For z = 0 To servobjchoice.GetUpperBound(0)
                            If dsRecommend.Tables("Recommend").Rows(.DataGrid1.CurrentRowIndex)(3).tolower.trim = servobjchoice(z).tolower.trim Then
                                DirectCast(ctrl, ComboBox).SelectedIndex = z
                                Exit For
                            End If
                        Next
                    ElseIf dsRecommend.Tables("Recommend").Rows(.DataGrid1.CurrentRowIndex)(2).trim = "Assistive Device" Then
                        'DirectCast(ctrl, ComboBox).DataSource = assisdevchoice
                        DirectCast(ctrl, ComboBox).Items.Clear()
                        For z = 0 To assisdevchoice.GetUpperBound(0)
                            DirectCast(ctrl, ComboBox).Items.Add(assisdevchoice(z))
                        Next
                        For z = 0 To assisdevchoice.GetUpperBound(0)
                            If dsRecommend.Tables("Recommend").Rows(.DataGrid1.CurrentRowIndex)(3).tolower.trim = assisdevchoice(z).tolower.trim Then
                                DirectCast(ctrl, ComboBox).SelectedIndex = z
                                Exit For
                            End If
                        Next
                    ElseIf dsRecommend.Tables("Recommend").Rows(.DataGrid1.CurrentRowIndex)(2).trim = "Behavior Plan" Then
                        'DirectCast(ctrl, ComboBox).DataSource = behaviorplanchoice
                        DirectCast(ctrl, ComboBox).Items.Clear()
                        For z = 0 To behaviorplanchoice.GetUpperBound(0)
                            DirectCast(ctrl, ComboBox).Items.Add(behaviorplanchoice(z))
                        Next
                        For z = 0 To behaviorplanchoice.GetUpperBound(0)
                            If dsRecommend.Tables("Recommend").Rows(.DataGrid1.CurrentRowIndex)(3).tolower.trim = behaviorplanchoice(z).tolower.trim Then
                                DirectCast(ctrl, ComboBox).SelectedIndex = z
                                Exit For
                            End If
                        Next
                        'Else
                        '    DirectCast(ctrl, ComboBox).DataSource = ""
                    End If
                End If
            Next
        End With 'RecommendForm

    End Sub
    Public Sub makerays()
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
            ReDim allservobj(dsRayItems.Tables("ServObj").Rows.Count - 1, 3)
            For x = 0 To allservobj.GetUpperBound(0)
                allservobj(x, 0) = ""
                allservobj(x, 1) = ""
                allservobj(x, 2) = ""
                allservobj(x, 3) = 0
            Next
            Dim ServObjRow As DataRow
            x = 0
            Dim found As Boolean
            For Each ServObjRow In dsRayItems.Tables("ServObj").Rows 'Do While .not.oServobj.eof
                found = False
                For z = 0 To allservobj.GetUpperBound(0)
                    If allservobj(z, 1) = ServObjRow("objno").trim Then ' oServobj.fields("objno").value) = 0 Then
                        found = True
                        Exit For
                    End If
                Next
                If Not found Then
                    allservobj(x, 0) = ServObjRow("objtitle").trim
                    allservobj(x, 1) = ServObjRow("objno").trim
                    allservobj(x, 2) = ServObjRow("title").trim
                    allservobj(x, 3) = ServObjRow("servobj_key")
                    x = x + 1
                End If
            Next
        Else
            allservobj(0, 0) = ""
            allservobj(0, 1) = ""
            allservobj(0, 2) = ""
            allservobj(0, 3) = 0
        End If

        tmpCmd.CommandText = "select objno,servobj_key from servobj where plan_key<=0 and client_key=" + openclikey.ToString.Trim
        daRayItems.SelectCommand = tmpCmd
        Try
            daRayItems.Fill(dsRayItems, "ServObj2")
        Catch ex As Exception
            MsgBox("Error: Unable to select from Servobj for client_key = " & openclikey.ToString.Trim & " and plan_key<=0 : " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select ServObj")
        End Try
        If dsRayItems.Tables("ServObj2").Rows.Count > 0 Then '.not.oServobj.eof Then
            ReDim allservobj2(dsRayItems.Tables("ServObj2").Rows.Count - 1, 1)
            For x = 0 To allservobj.GetUpperBound(0)
                allservobj2(x, 0) = ""
                allservobj2(x, 1) = 0
            Next
            Dim ServObj2Row As DataRow
            x = 0
            Dim found As Boolean
            For Each ServObj2Row In dsRayItems.Tables("ServObj2").Rows 'Do While .not.oServobj.eof
                found = False
                For z = 0 To allservobj2.GetUpperBound(0)
                    If allservobj2(z, 0) = ServObj2Row("objno").trim Then ' oServobj.fields("objno").value) = 0 Then
                        found = True
                        Exit For
                    End If
                Next
                If Not found Then
                    allservobj2(x, 0) = ServObj2Row("objno").trim
                    allservobj2(x, 1) = ServObj2Row("servobj_key")
                    x = x + 1
                End If
            Next
        Else
            allservobj2(0, 0) = ""
            allservobj2(0, 1) = 0
        End If

        tmpCmd.CommandText = "select rtrim(objectiv.objno)+' '+rtrim(objectiv.progtitle) as tobjtitle,objno,progtitle,obj_key from objectiv where completed='01/01/1900' and client_key=" + openclikey.ToString.Trim
        daRayItems.SelectCommand = tmpCmd
        Try
            daRayItems.Fill(dsRayItems, "TrainObj")
        Catch ex As Exception
            MsgBox("Error: Unable to select from objectiv for client_key = " & openclikey.ToString.Trim & " : " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select objectiv")
        End Try
        If dsRayItems.Tables("TrainObj").Rows.Count > 0 Then '.not.oTrainobj.eof Then
            ReDim alltobj(dsRayItems.Tables("TrainObj").Rows.Count - 1, 3)
            Dim TrainObjRow As DataRow
            x = 0
            For Each TrainObjRow In dsRayItems.Tables("TrainObj").Rows 'Do While .not.oTrainobj.eof
                alltobj(x, 0) = TrainObjRow("tobjtitle").trim
                alltobj(x, 1) = TrainObjRow("objno").trim
                alltobj(x, 2) = TrainObjRow("progtitle").trim
                alltobj(x, 3) = TrainObjRow("obj_key")
                x = x + 1
            Next
        Else
            alltobj(0, 0) = ""
            alltobj(0, 1) = ""
            alltobj(0, 2) = ""
            alltobj(0, 3) = 0
        End If

        tmpCmd.CommandText = "select objno,obj_key from objectiv where client_key=" + openclikey.ToString.Trim
        daRayItems.SelectCommand = tmpCmd
        Try
            daRayItems.Fill(dsRayItems, "TrainObj2")
        Catch ex As Exception
            MsgBox("Error: Unable to select from objectiv for client_key = " & openclikey.ToString.Trim & " : " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select objectiv")
        End Try
        If dsRayItems.Tables("TrainObj2").Rows.Count > 0 Then 'If .not.oTrainobj.eof Then
            ReDim alltobj2(dsRayItems.Tables("TrainObj2").Rows.Count - 1, 1)
            Dim TrainObj2Row As DataRow
            z = 0
            For Each TrainObj2Row In dsRayItems.Tables("TrainObj2").Rows 'Do While .not.oTrainobj.eof
                alltobj2(z, 0) = TrainObj2Row("objno").trim
                alltobj2(z, 1) = TrainObj2Row("obj_key")
                z = z + 1
            Next
        Else
            alltobj2(0, 0) = ""
            alltobj2(0, 1) = 0
        End If

        tmpCmd.CommandText = "select devicetype,assisdev_key from assisdev where client_key=" + openclikey.ToString.Trim + "order by devicetype"
        daRayItems.SelectCommand = tmpCmd
        Try
            daRayItems.Fill(dsRayItems, "assisdev")
        Catch ex As Exception
            MsgBox("Error: Unable to select from assisdev for client_key = " & openclikey.ToString.Trim & " : " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select assisdev")
        End Try
        If dsRayItems.Tables("assisdev").Rows.Count > 0 Then 'If .not.oAssisDev.eof Then
            ReDim allassisdev(dsRayItems.Tables("assisdev").Rows.Count - 1, 1)
            Dim AssisDevRow As DataRow
            z = 0
            For Each AssisDevRow In dsRayItems.Tables("assisdev").Rows 'Do While .not.oAssisDev.eof
                allassisdev(z, 0) = AssisDevRow("devicetype").trim
                allassisdev(z, 1) = AssisDevRow("assisdev_key")
                z = z + 1
            Next
        Else
            allassisdev(0, 0) = ""
            allassisdev(0, 1) = 0
        End If

        tmpCmd.CommandText = "select behavobjno,behavtitle from clients where client_key=" + openclikey.ToString.Trim
        daRayItems.SelectCommand = tmpCmd
        Try
            daRayItems.Fill(dsRayItems, "clients")
        Catch ex As Exception
            MsgBox("Error: Unable to select from Clients for client_key = " & openclikey.ToString.Trim & " : " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select clients")
        End Try
        If dsRayItems.Tables("clients").Rows.Count > 0 Then 'If .not.oCli.eof Then
            Dim ClientRow As DataRow
            For Each ClientRow In dsRayItems.Tables("clients").Rows
                behaviorplantitle(0) = ClientRow("behavobjno").trim + " " + ClientRow("behavtitle").trim
                behaviorplanchoice(0) = ClientRow("behavobjno").trim + " " + ClientRow("behavtitle").trim
            Next
        Else
            behaviorplantitle(0) = ""
            behaviorplanchoice(0) = ""
        End If
        If "" = behaviorplantitle(0).trim Then
            bpdex = -1
        Else
            bpdex = 0
        End If
        ReDim Preserve behaviorplanchoice(bpdex + 2)
        behaviorplankey(0) = 0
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
                ReDim Preserve behaviorplantitle(behaviorplantitle.GetUpperBound(0) + (dsRayItems.Tables("bhvplans").Rows.Count - 1))
                ReDim Preserve behaviorplankey(behaviorplankey.GetUpperBound(0) + (dsRayItems.Tables("bhvplans").Rows.Count - 1))
                ReDim Preserve behaviorplanchoice(behaviorplanchoice.GetUpperBound(0) + dsRayItems.Tables("bhvplans").Rows.Count)
                For Each bhvplansRow In dsRayItems.Tables("bhvplans").Rows
                    If Not bhvplansRow("objno").trim & " " & bhvplansRow("title").trim = behaviorplantitle(0).trim Then
                        bpdex = bpdex + 1
                        behaviorplantitle(bpdex) = bhvplansRow("objno").trim + " " + bhvplansRow("title").trim
                        behaviorplankey(bpdex) = bhvplansRow("bhvpln_key")
                        behaviorplanchoice(bpdex) = bhvplansRow("objno").trim + " " + bhvplansRow("title").trim
                    Else
                        behaviorplankey(1) = bhvplansRow("bhvpln_key")
                    End If
                Next
            End If
        End If
        behaviorplanchoice(bpdex + 1) = "Create"
        behaviorplanchoice(bpdex + 2) = "None"

        If allservobj.GetUpperBound(0) > 0 Then
            ReDim servobjchoice(allservobj.GetUpperBound(0))
            For z = 0 To allservobj.GetUpperBound(0)
                servobjchoice(z) = allservobj(z, 0)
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
                objchoice(z) = alltobj(z, 0)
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
                assisdevchoice(z) = allassisdev(z, 1)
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

    Friend Sub ActionDisableSpellChkr(ByVal sender As Object, ByVal e As System.EventArgs)

        RecommendForm.MyBase.btnSpellChkr.Enabled = False

    End Sub 'ActionDisableSpellChkr

    Friend Sub ActionOnDataGrid1_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs)

        SetDataSource()

    End Sub 'ActionOnDataGrid1_CurrentCellChanged

    Private Sub PostCreate()
        'With thisform.gsel1
        '      If .textbox4.rowsource = "objchoice" Then
        '          thisform.makerays()
        '          If fromgoalsnum > 0 Then
        '              newobjkey = fromgoalsnum
        '              newobjelem = ascan(alltobj, newobjkey, 1, 0, 0, 15)
        '              .textbox4.listindex = newobjelem
        '    .dataray[.list.listindex,11]=0
        '              If newobjelem > 0 Then
        '      .dataray[.list.listindex,12]=alltobj[newobjelem,4]
        '              Else
        '      .dataray[.list.listindex,12]=0
        '              End If
        '    .dataray[.list.listindex,13]=0
        '              .textbox4.requery()
        '              .textbox4.refresh()
        '          End If
        'case .textbox4.rowsource="servobjchoice"
        '          thisform.makerays()
        '          If fromgoalssonum > 0 Then
        '              newsobjkey = fromgoalssonum
        '              newsobjelem = ascan(allservobj, newsobjkey, 1, 0, 0, 15)
        '              .textbox4.listindex = newsobjelem
        '              If newsobjelem > 0 Then
        '      .dataray[.list.listindex,11]=allservobj[newsobjelem,4]
        '              Else
        '      .dataray[.list.listindex,12]=0
        '              End If
        '    .dataray[.list.listindex,12]=0
        '    .dataray[.list.listindex,13]=0
        '              .textbox4.requery()
        '              .textbox4.refresh()
        '          End If
        'case .textbox4.rowsource="assisdevchoice"
        '          thisform.makerays()
        '          newsasdevkey = asdevnum
        '          newsasdevelem = ascan(allassisdev, newsasdevkey, 1, 0, 0, 15)
        '          .textbox4.listindex = newsasdevelem
        '  .dataray[.list.listindex,11]=0
        '  .dataray[.list.listindex,12]=0
        '          If newsasdevelem > 0 Then
        '    .dataray[.list.listindex,13]=allassisdev[newsasdevelem,2]
        '          Else
        '    .dataray[.list.listindex,13]=0
        '          End If
        '          .textbox4.requery()
        '          .textbox4.refresh()
        'case .textbox4.rowsource="behaviorplanchoice"
        '          thisform.makerays()
        '          .textbox4.requery()
        '          .textbox4.refresh()
        '          endcase()
        '          .textbox4.requery()
        '          .textbox4.refresh()
        '          .bok.setfocus()
        '          endwith()
    End Sub

    Friend Sub ActionOnHTextBox1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With RecommendForm
            .MyBase.btnSpellChkr.Enabled = True
            TextToCheck = .HTextBox1.Text
            ControlBeingChecked = .HTextBox1
        End With 'RecommendForm

    End Sub 'ActionOnHTextBox1_GotFocus

    Friend Sub ActionOnHTextBox2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With RecommendForm
            .MyBase.btnSpellChkr.Enabled = True
            TextToCheck = .HTextBox2.Text
            ControlBeingChecked = .HTextBox2
        End With 'RecommendForm

    End Sub 'ActionOnHTextBox2_GotFocus

    Friend Sub ActionOnHTextBox3_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With RecommendForm
            .MyBase.btnSpellChkr.Enabled = True
            TextToCheck = .HTextBox3.Text
            ControlBeingChecked = .HTextBox3
        End With 'RecommendForm

    End Sub 'ActionOnHTextBox3_GotFocus

End Class
