Imports System.Data.Odbc
Imports System.IO
Imports PPSGlobal
Imports System.Reflection

Public Class TrainObj
    'Inherits System.Windows.Forms.Form
    Public fromgoalsnum, fromgoalssonum
    Private labname, labelname
    Public origHeight As Integer
    Public origWidth As Integer
    Public MouseIsDown = 0
    Public TrainObjInsertCmd, TrainObjUpdateCommand, TrainObjDeleteCommand, RecommendInsertCommand, RecommendUpdateCommand, RecommendDeleteCommand As OdbcCommand
    Public formpast, formcap, formcp As String
    ' Data Tables
    Public AllStaffTable As New DataTable
    'Data Adapters
    Public daTrainObj As New OdbcDataAdapter
    Public daSched As New OdbcDataAdapter
    Public daXferStuff As New OdbcDataAdapter
    'Data Sets
    Public dsTrainObj As New DataSet
    Public dsSched As New DataSet
    Public dsXferStuff As New DataSet
    'Connections
    Private TrainObjConnection As New OdbcConnection(strconn)
    Private SchedConnection As New OdbcConnection(strconn)
    Private TabConnection As New OdbcConnection(strconn)
    'Commands
    Private TrainObjCmd As OdbcCommand
    Private SchedCmd As OdbcCommand
    Private TabCmd As OdbcCommand
    Private XferStuffCmd As OdbcCommand
    'Transactions
    Dim SchedTrans As OdbcTransaction
    Dim TrainObjTrans As OdbcTransaction
    '
    Public TrainObjTransCommitted, SchedTransCommitted As Boolean
    Public inedit, inload, inSchededit, just, entire, justthis, clash_told As Boolean
    Public PriorityRay(2) As String
    Public toStatusRay(5) As String
    Public allservobj(0, 3)
    Public allservobj2(0, 1)
    Public alltobj(0, 3)
    Public alltobj2(0, 1)
    Public allassisdev(0, 1)
    Public behaviorplanchoice(0)
    Public behaviorplantitle(0)
    Public behaviorplankey(0)
    Public servobjchoice(0)
    Public objchoice(0)
    Public assisdevchoice(0)
    Public rtyperay(7)
    Public WhichGrid As String
    Public bpdex, which1key As Integer
    Public TabCount, DeferredUpdateCount As Integer
    Private DeferredUpdateRay(0) As String
    Public aTabLabels(0, 8)
    Public perses(1)
    Public MonDays(0)
    Public schedloc(0)
    Public objnoray(0, 1)
    Public ButtonCount As Integer = 0
    Public Const WM_LBUTTONDOWN As Integer = &H201
    Public Const WM_LBUTTONUP As Integer = &H202

    Private Sub TrainObj_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
        GetTabLabels()
        Me.Visible = False
        inload = True
        DeferredUpdateCount = -1
        TrainObjTransCommitted = True
        SchedTransCommitted = True
        inedit = False
        TrainObjForm = Me
        origHeight = Me.Height
        origWidth = Me.Width
        Me.origHeight = Me.ClientSize.Height
        Me.origWidth = Me.ClientSize.Width
        Height = PPSMainForm.ClientRectangle.Height - SystemInformation.MenuHeight
        Width = PPSMainForm.ClientRectangle.Width
        Top = heightTitleBar + SystemInformation.MenuHeight + borderSize
        Left = 0
        ResizeMe2(Me)
        Me.Visible = True
        Me.TabPage1.Visible = True
        Me.TabPage2.Visible = True
        Me.TabPage3.Visible = True
        Me.TabPage4.Visible = True
        perses(0) = "Periods"
        perses(1) = "Sessions"
        toStatusRay(0) = ""
        toStatusRay(1) = "Proposed"
        toStatusRay(2) = "Approved"
        toStatusRay(3) = "Approved (start later)"
        toStatusRay(4) = "Disapproved"
        toStatusRay(5) = "Discontinued"
        LoadScheduleLoc()
        Dim tq As String
        If past Then
            'helpvect = "OBJHIST"
            formpast = "Past "
            formcap = mkplural(refertotrain)
            formcp = " for "
            Me.Text = formpast + formcap + formcp + openfirst + " " + openmiddle + " " + openlast
        Else
            'helpvect = "TRAINOBJ"
            formcap = mkplural(refertotrain)
            formcp = " for "
            Me.Text = formcap + formcp + openfirst + " " + openmiddle + " " + openlast
        End If
        LoadTrainObjData()

        Me.pf1_p1_Combo2.DataSource = perses

        AllStaffTable.Columns.Add("StaffName")
        AllStaffTable.Columns.Add("StaffKey")
        Dim r As Integer
        For r = 0 To allStaff.GetUpperBound(0)
            AllStaffTable.Rows.Add(New Object() {allStaff(r).StaffName, allStaff(r).StaffKey})
        Next
        Me.pf1_p3_Combo2.DataSource = AllStaffTable
        Me.pf1_p3_Combo2.DisplayMember = "StaffName"
        Me.pf1_p3_Combo2.ValueMember = "StaffKey"
        Me.pf1_p3_Pickfly1.DataSource = alldisc
        Me.DataGrid1.DataSource = dsTrainObj
        Me.DataGrid1.DataMember = "TrainObj"

        '	0.	objectiv.objno,
        '	1.	progtitle,
        Me.pf1_p1_Text3.DataBindings.Add("Text", dsTrainObj, "TrainObj.condition") '2.	condition,
        Me.pf1_p1_Text4.DataBindings.Add("Text", dsTrainObj, "TrainObj.objective") '3.	objective,
        Me.pf1_p1_Text5.DataBindings.Add("Text", dsTrainObj, "TrainObj.criterimon") ' 4. criterimon,
        Me.pf1_p1_Text6.DataBindings.Add("Text", dsTrainObj, "TrainObj.criterilas") ' 5. criterilas,
        Me.pf1_p1_Combo2.DataBindings.Add("Text", dsTrainObj, "TrainObj.criteriper") '	6.	criteriper,
        Me.Edit1.DataBindings.Add("Text", dsTrainObj, "TrainObj.strategy") '	7.	strategy,
        Me.pf2_p1_Edit1.DataBindings.Add("Text", dsTrainObj, "TrainObj.strategy") '	7.	strategy,
        'Me.pf1_p2_OptionGroup1.DataBindings.Add("Checked", dsTrainObj, "TrainObj.progmeasur") '	8.	progmeasur,
        'Me.pf1_p2_og1_Option1.DataBindings.Add("Checked", dsTrainObj, "TrainObj.progmeasur") '	8.	progmeasur,
        'Me.pf1_p2_og1_Option2.DataBindings.Add("Checked", dsTrainObj, "TrainObj.progmeasur") '	8.	progmeasur,
        Me.pf1_p2_Text1.DataBindings.Add("Text", dsTrainObj, "TrainObj.data") '	9.	data,
        '	10.	increase,
        Me.pf1_p2_Edit1.DataBindings.Add("Text", dsTrainObj, "TrainObj.taskanal") '	11.	taskanal,
        '	12.	taskanalcount,
        'Me.pf1_p2_OptionGroup3.DataBindings.Add("Checked", dsTrainObj, "TrainObj.chaintype") '	13.	chaintype,
        'Me.pf1_p2_og3_Option1.DataBindings.Add("Checked", dsTrainObj, "TrainObj.chaintype") '	13.	chaintype,
        'Me.pf1_p2_og3_Option2.DataBindings.Add("Checked", dsTrainObj, "TrainObj.chaintype") '	13.	chaintype,
        'Me.pf1_p2_og3_Option3.DataBindings.Add("Checked", dsTrainObj, "TrainObj.chaintype") '	13.	chaintype,
        'Me.pf1_p2_og2_Option2.DataBindings.Add("Checked", dsTrainObj, "TrainObj.indepyesno") '	14.	indepyesno,
        'Me.pf1_p2_og2_Option1.DataBindings.Add("Checked", dsTrainObj, "TrainObj.indepyesno") '	14.	indepyesno,
        '.pf1_p2_Edit2.controlsource = "thisform.gsel1.dataray[max(1,thisform.gsel1.list.listindex),16]"
        Me.pf1_p2_Edit2.DataBindings.Add("Text", dsTrainObj, "TrainObj.perflevel") '	15.	perflevel,
        '	16.	perflevelcount,
        '	17.	evalmon,
        '	18.	evalday,
        Me.pf1_p3_Text1.DataBindings.Add("Value", dsTrainObj, "TrainObj.startdate") '	19.	objectiv.startdate,
        Me.pf1_p3_Text2.DataBindings.Add("Value", dsTrainObj, "TrainObj.target") '	20.	objectiv.target
        Me.pf1_p3_Text3.DataBindings.Add("Value", dsTrainObj, "TrainObj.completed") '	21.	objectiv.completed,
        Me.pf1_p3_Check1.DataBindings.Add("Checked", dsTrainObj, "TrainObj.priority") '	22.	priority,
        Me.pf1_p3_Check4.DataBindings.Add("Checked", dsTrainObj, "TrainObj.is_service") '	23.	is_service,
        Me.pf1_p3_Check3.DataBindings.Add("Checked", dsTrainObj, "TrainObj.usebaselin") '	24.	usebaselin,
        Me.pf1_p3_Text4.DataBindings.Add("Text", dsTrainObj, "TrainObj.basestep") '	25.	basestep,
        Me.pf1_p3_Check2.DataBindings.Add("Checked", dsTrainObj, "TrainObj.usesubtarg") '	26.	usesubtarg,
        Me.pf1_p3_Text5.DataBindings.Add("Text", dsTrainObj, "TrainObj.subtarstep") '	27.	subtarstep,
        '	28.	objectiv.resp_key,
        Me.pf1_p3_Combo1.DataBindings.Add("Text", dsTrainObj, "TrainObj.discipline") '	29.	objectiv.discipline,
        '	30.	progsteps,
        '	31.	progstepscount,
        '	32.	objectiv.totaltask,
        '	33.	objectiv.env_factor,
        '	34.	'' as goals.amplified,
        '	35.	'' as goals.goalno,
        '	36.	rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle as resfull,
        '	37.	objectiv.is_current,
        Me.pf1_p3_Edit1.DataBindings.Add("Text", dsTrainObj, "TrainObj.longgoal") '	38.	objectiv.longgoal,
        '	39.	'' as goals.title, (replacint reason,)
        Me.pf1_p3_Combo3.DataBindings.Add("Text", dsTrainObj, "TrainObj.status") '	40.	objectiv.status,
        Me.pf1_p3_Combo3.DataSource = toStatusRay
        Me.pf1_p3_Combo3.DisplayMember = "status"
        Me.pf1_p1_Text1.DataBindings.Add("Text", dsTrainObj, "TrainObj.criteria") '41. objectiv.criteria,
        Me.pf1_p3_Text6.DataBindings.Add("Value", dsTrainObj, "TrainObj.termdate") '	42.	objectiv.termdate,
        If TabCount > 1 Then
            Me.pf2_p2_Edit1.DataBindings.Add("Text", dsTrainObj, "TrainObj.strategy2") '	43.	objectiv.strategy2,
            If TabCount > 2 Then
                Me.pf2_p3_Edit1.DataBindings.Add("Text", dsTrainObj, "TrainObj.strategy3") '	44.	objectiv.strategy3,
                If TabCount > 3 Then
                    Me.pf2_p4_Edit1.DataBindings.Add("Text", dsTrainObj, "TrainObj.strategy4") '	45.	objectiv.strategy4,
                    If TabCount > 4 Then
                        Me.pf2_p5_Edit1.DataBindings.Add("Text", dsTrainObj, "TrainObj.strategy5") '	46.	objectiv.strategy5,
                        If TabCount > 5 Then
                            Me.pf2_p6_Edit1.DataBindings.Add("Text", dsTrainObj, "TrainObj.strategy6") '	47.	objectiv.strategy6,
                        End If
                    End If
                End If
            End If
        End If
        '   48. objective.evalmethod,
        '   49. objective.hasprogram,
        '   50. objective.revfirst,
        '   51. objective.revlast,
        '	52.	objectiv.obj_key  


        '	0.	objectiv.objno,
        '	1.	progtitle,
        Dim ts1 As New DataGridTableStyle
        ts1.MappingName = "TrainObj"

        Dim myDataCol As New DataGridTextBoxColumn
        Dim myDataCol2 As New DataGridTextBoxColumn
        Dim myDataCol3 As New DataGridTextBoxColumn
        myDataCol.HeaderText = "ObjNo."
        myDataCol.MappingName = "objno"
        myDataCol.Width = 0.1 * Me.DataGrid1.Width
        ts1.GridColumnStyles.Add(myDataCol)
        myDataCol2.HeaderText = "Title"
        myDataCol2.MappingName = "progtitle"
        myDataCol2.Width = 0.8 * Me.DataGrid1.Width
        ts1.GridColumnStyles.Add(myDataCol2)
        ts1.GridColumnStyles.Add(myDataCol3)
        Me.DataGrid1.TableStyles.Add(ts1)

        Me.DataGrid1.CaptionVisible = False
        Me.g1Insert.Enabled = permitted("Objectiv", "Insert")
        Me.g1Edit.Enabled = permitted("Objectiv", "Update")
        Me.g1Delete.Enabled = permitted("Objectiv", "Delete")
        Me.g1Custom.Visible = False
        Me.g1Options.Visible = False
        Me.g1Done.Visible = False
        If past Then
            If Me.g1Delete.Enabled Then
                g1Custom.Visible = True
            Else
                g1Custom.Visible = False
            End If
        End If
        ButtonCount = 0
        If g1Insert.Visible Then
            ButtonCount = ButtonCount + 1
        End If
        If g1Edit.Visible Then
            ButtonCount = ButtonCount + 1
        End If
        If g1Delete.Visible Then
            ButtonCount = ButtonCount + 1
        End If
        If g1Custom.Visible Then
            ButtonCount = ButtonCount + 1
        End If
        If g1Options.Visible Then
            ButtonCount = ButtonCount + 1
        End If
        If g1Done.Visible Then
            ButtonCount = ButtonCount + 1
        End If
        With Me
            Dim NextButtonLeft As Integer
            Dim ButtonWidth As Integer = .DataGrid1.Width * (1 / ButtonCount)
            .g1Insert.Width = ButtonWidth
            NextButtonLeft = .g1Insert.Left + ButtonWidth
            If .g1Edit.Visible Then
                .g1Edit.Width = ButtonWidth
                .g1Edit.Left = NextButtonLeft
                NextButtonLeft = .g1Edit.Left + ButtonWidth
            End If
            If .g1Delete.Visible Then
                .g1Delete.Width = ButtonWidth
                .g1Delete.Left = NextButtonLeft
                NextButtonLeft = .g1Delete.Left + ButtonWidth
            End If
            If .g1Options.Visible Then
                .g1Options.Width = ButtonWidth
                .g1Options.Left = NextButtonLeft
                NextButtonLeft = .g1Options.Left + ButtonWidth
            End If
            If .g1Custom.Visible Then
                .g1Custom.Width = ButtonWidth
                .g1Custom.Left = NextButtonLeft
                NextButtonLeft = .g1Options.Left + ButtonWidth
            End If
            If .g1Done.Visible Then
                .g1Done.Width = ButtonWidth
                .g1Done.Left = NextButtonLeft
                NextButtonLeft = .g1Options.Left + ButtonWidth
            End If
        End With
        Me.g1OK.Width = Me.DataGrid1.Width * 0.5
        Me.g1Cancel.Width = Me.g1OK.Width
        Me.g1OK.Left = Me.DataGrid1.Left
        Me.g1Cancel.Left = Me.g1OK.Left + Me.g1OK.Width
        Me.g1OK.Visible = False
        Me.g1Cancel.Visible = False
        'If past And Me.g1Delete.Enabled Then
        '    Me.g1Insert.Width = Me.DataGrid1.Width * 0.25
        '    Me.g1Edit.Left = Me.g1Insert.Left + Me.g1Insert.Width '+ 1
        '    Me.g1Edit.Width = Me.DataGrid1.Width * 0.25
        '    Me.g1Delete.Width = Me.DataGrid1.Width * 0.25
        '    Me.g1Delete.Left = Me.g1Edit.Left + Me.g1Edit.Width '+ 1
        '    Me.g1Options.Width = Me.DataGrid1.Width * 0.25
        '    Me.g1Options.Left = Me.g1Delete.Left + Me.g1Delete.Width '+ 1
        'Else
        '    Me.g1Insert.Width = Me.DataGrid1.Width * 0.33
        '    Me.g1Edit.Left = Me.g1Insert.Left + Me.g1Insert.Width '+ 1
        '    Me.g1Edit.Width = Me.DataGrid1.Width * 0.33
        '    Me.g1Delete.Width = Me.DataGrid1.Width * 0.33
        '    Me.g1Delete.Left = Me.g1Edit.Left + Me.g1Edit.Width '+ 1
        'End If

        If FromCarePlan Then
            'thisform.windowtype = 1
            'With thisform.gsel1
            '    si = ascan(.dataray, careplanform.itemkey, 1, 0, tobj_gs1_pkey, 8)
            '    .list.listindex = si
            '    .list.interactivechange()
            'end with
        ElseIf FromRec Then
            ''recform.alwaysontop=false
            ''trainobjform.alwaysontop=true
            'If observe Then
            '    thisform.gsel1.list.ListIndex=ascan(thisform.gsel1.dataray,recform.gsel1.dataray[max(1,recform.gsel1.list.listindex),12],1,0,alen(thisform.gsel1.dataray,2),8)
            'Else
            '    g1Insert_Click(sender, e)
            '    thisform.gsel1.textbox2.value = recform.gsel1.textbox1.value
            'End If
        ElseIf FromAssess Then
            ''assessorform.alwaysontop=false
            ''trainobjform.alwaysontop=true
            'If observe Then
            '    thisform.gsel1.list.ListIndex=ascan(thisform.gsel1.dataray,assessorform.pageframe1.page4.gsel1.dataray[max(1,assessorform.pageframe1.page4.gsel1.list.listindex),11],1,0,alen(thisform.gsel1.dataray,2),8)
            'Else
            '    thisform.gsel1.binsert.click()
            '    thisform.gsel1.textbox2.value = assessorform.pageframe1.page4.gsel1.textbox1.value
            'End If
            'thisform.pageframe1.page1.refresh()
            'thisform.pageframe1.page2.refresh()
            'thisform.pageframe1.page3.refresh()
        ElseIf FromGoals Then
            ''goalform.alwaysontop=false
            ''trainobjform.alwaysontop=true
            'If observe Then
            '    thisform.gsel1.list.ListIndex=ascan(thisform.gsel1.dataray,goalform.gsel2.dataray[max(1,goalform.gsel2.list.listindex),6],1,0,alen(thisform.gsel1.dataray,2),8)
            'Else
            '    thisform.gsel1.binsert.click()
            '    thisform.gsel1.textbox2.value = goalform.gsel2.textbox1.value
            'End If
        ElseIf FromAddAewObjective Then
            g1Insert_Click(sender, e)
        End If
        If past Then
            Me.TabPage4.Visible = False 'thisform.pageframe1.pagecount = 3
        Else
            ''With thisform.pageframe1.page4.gsel7
            'If Not del And Not ins And Not fromgoals And Not fromassess And Not fromrec Then
            '    .list.listindex = 0
            '    For zx = 1 To .rowcount
            '        if trim(.dataray[zx,1])==trim(thisform.gsel1.dataray[thisform.gsel1.list.listindex,1])
            '            .list.listindex = zx
            '            .list.interactivechange()
            '        End If
            '    Next
            'End If
            ''end with
            'thisform.pageframe1.page3.text6.visible = False
            'thisform.pageframe1.page3.label10.visible = False
            'allstaffrow = 0
            'allstaffelem=ascan(allstaff,thisform.pageframe1.page4.gsel7.dataray[max(1,thisform.pageframe1.page4.gsel7.list.listindex),28])
            'If allstaffelem > 0 Then
            '    allstaffrow = asubscript(allStaff, allstaffelem, 1)
            'End If
            'thisform.pageframe1.page4.resp_combo.listindex = allstaffrow
        End If
        cycleme()
        If Not usecriteria Then
            Me.pf1_p1_Text1.Visible = False
            Me.pf1_p1_Label3.Visible = False
        Else
            Me.pf1_p1_Text1.Visible = True
            Me.pf1_p1_Label3.Visible = True
        End If


        Dim z As Integer
        If TrainObjPage.IndexOf("Add a New Objective") >= 0 Then
            g1Insert_Click(sender, e)
        ElseIf TrainObjPage.IndexOf("Past Objectives") > 0 Then
            ' do Nothing
            SetupProgressRadios()
            SeeRightFields()
            enabler(False)
        Else
            ' locate objective selected from the menu
            Dim ObjFoundInList As Boolean = False
            For z = 0 To TrainObjTitleRay.GetUpperBound(0)
                If TrainObjTitleRay(z).Trim = TrainObjPage.Trim Then
                    Dim y As Integer
                    For y = 0 To dsTrainObj.Tables("TrainObj").Rows.Count - 1
                        If dsTrainObj.Tables("TrainObj").Rows(y)(52) = TrainObjKeyRay(z) Then
                            ObjFoundInList = True
                            Me.DataGrid1.CurrentRowIndex = y
                            Exit For
                        End If
                    Next
                    If ObjFoundInList Then
                        Exit For
                    End If
                End If
            Next
            respandgoal()
            SetupProgressRadios()
            SeeRightFields()
            enabler(False)
            If Not past Then
                LoadSchedule()
                ' Set Data Sources for Schedule combo boxes
                'Me.pf1_p4_resp_Combo.DataSource = allStaff
                '
                Me.DataGrid2.DataSource = dsSched
                Me.DataGrid2.DataMember = "Sched"
                Dim ts2 As New DataGridTableStyle
                ts2.MappingName = "Sched"

                Dim myDataCol4 As New DataGridTextBoxColumn
                Dim myDataCol5 As New DataGridTextBoxColumn
                Dim myDataCol6 As New DataGridTextBoxColumn
                myDataCol4.HeaderText = "" '"ObjNo."
                myDataCol4.MappingName = "objno"
                myDataCol4.Width = 0.15 * Me.DataGrid2.Width
                ts2.GridColumnStyles.Add(myDataCol4)
                myDataCol5.HeaderText = "" '"Title"
                myDataCol5.MappingName = "progtitle"
                myDataCol5.Width = 0.75 * Me.DataGrid2.Width
                ts2.GridColumnStyles.Add(myDataCol5)
                ts2.GridColumnStyles.Add(myDataCol6)
                Me.DataGrid2.TableStyles.Add(ts2)

                Me.DataGrid2.CaptionVisible = False
                Me.g2Insert.Width = Me.DataGrid2.Width * 0.33
                Me.g2Edit.Left = Me.g2Insert.Left + Me.g2Insert.Width '+ 1
                Me.g2Edit.Width = Me.DataGrid2.Width * 0.33
                Me.g2Delete.Width = Me.DataGrid2.Width * 0.33
                Me.g2Delete.Left = Me.g2Edit.Left + Me.g2Edit.Width '+ 1
                Me.g2Insert.Enabled = permitted("Schedule", "Insert")
                Me.g2Edit.Enabled = permitted("Schedule", "Update")
                Me.g2Delete.Enabled = permitted("Schedule", "Delete")
                Me.g2OK.Width = Me.DataGrid2.Width * 0.5
                Me.g2Cancel.Width = Me.g2OK.Width
                Me.g2OK.Left = Me.DataGrid2.Left
                Me.g2Cancel.Left = Me.g2OK.Left + Me.g2OK.Width
                Me.g2OK.Visible = False
                Me.g2Cancel.Visible = False

                Me.pf1_p4_objno_Combo.DataBindings.Add("Text", dsSched, "Sched.objno") '* 0  objno,
                '***Me.pf1_p4_objno_Combo.DataSource = objnoray
                'Me.pf1_p4_objno_Combo.ValueMember = "objno"
                Me.pf1_p4_progtitle_Text.DataBindings.Add("Text", dsSched, "Sched.progtitle") '* 1  progtitle,
                '* 2  rtrim(staff.last)+', '+rtrim(staff.first)+' '+staff.middle AS resfull,
                Me.pf1_p4_location_Combo.DataBindings.Add("Text", dsSched, "Sched.location") '* 3  schedule.location,
                Me.pf1_p4_location_Combo.DataSource = schedloc
                'Me.pf1_p4_location_Combo.ValueMember = "location"
                Me.pf1_p4_time_Text.DataBindings.Add("Text", dsSched, "Sched.t_time") '* 4  t_time,
                Me.pf1_p4_Spinner1.DataBindings.Add("Value", dsSched, "Sched.durationhr") '* 5  durationhr,
                Me.pf1_p4_Spinner2.DataBindings.Add("Value", dsSched, "Sched.durationmn") '* 6  durationmn,
                Me.pf1_p4_mon_CheckBox1.DataBindings.Add("Checked", dsSched, "Sched.monday") '* 7  monday,
                Me.pf1_p4_tues_CheckBox2.DataBindings.Add("Checked", dsSched, "Sched.tuesday") '* 8  tuesday,
                Me.pf1_p4_wed_CheckBox3.DataBindings.Add("Checked", dsSched, "Sched.wednesday") '* 9  wednesday,
                Me.pf1_p4_thur_checkbox4.DataBindings.Add("Checked", dsSched, "Sched.thursday") '* 10 thursday,
                Me.pf1_p4_fri_CheckBox5.DataBindings.Add("Checked", dsSched, "Sched.friday") '* 11 friday,
                Me.pf1_p4_sat_CheckBox6.DataBindings.Add("Checked", dsSched, "Sched.saturday") '* 12 saturday,
                Me.pf1_p4_sun_CheckBox7.DataBindings.Add("Checked", dsSched, "Sched.sunday") '* 13 sunday,
                Me.pf1_p4_rmon_CheckBox8.DataBindings.Add("Checked", dsSched, "Sched.rmonday") '* 14 rmonday,
                Me.pf1_p4_rtues_CheckBox9.DataBindings.Add("Checked", dsSched, "Sched.rtuesday") '* 15 rtuesday,
                Me.pf1_p4_rwed_CheckBox10.DataBindings.Add("Checked", dsSched, "Sched.rwednesday") '* 16 rwednesday,
                Me.pf1_p4_rthur_CheckBox11.DataBindings.Add("Checked", dsSched, "Sched.rthursday") '* 17 rthursday, "
                Me.pf1_p4_rfri_CheckBox12.DataBindings.Add("Checked", dsSched, "Sched.rfriday") '* 18 rfriday,
                Me.pf1_p4_rsat_CheckBox13.DataBindings.Add("Checked", dsSched, "Sched.rsaturday") '* 29 rsaturday,
                Me.pf1_p4_rsun_CheckBox14.DataBindings.Add("Checked", dsSched, "Sched.rsunday") '* 20 rsunday,
                '* 21 recorddata,
                Me.pf1_p4_do_Text.DataBindings.Add("Text", dsSched, "Sched.anytime") '* 22 anytime,
                Me.pf1_p4_do_Combo.DataBindings.Add("Text", dsSched, "Sched.anyper") '* 23 anyper,
                Me.pf1_p4_do_Combo.DataSource = MonDays
                'Me.pf1_p4_do_Combo.ValueMember = "anyper"
                Me.pf1_p4_record_Text.DataBindings.Add("Text", dsSched, "Sched.ranytime") '* 24 ranytime,
                Me.pf1_p4_record_Combo.DataBindings.Add("Text", dsSched, "Sched.ranyper") '* 25 ranyper,
                Me.pf1_p4_record_Combo.DataSource = MonDays
                'Me.pf1_p4_record_Combo.ValueMember = "ranyper"
                '* 26 t_time as bogus,
                Me.pf1_p4_resp_Combo.DataBindings.Add("Text", dsSched, "Sched.resp_key") '* 27 resp_key,
                Me.pf1_p4_resp_Combo.DataSource = AllStaffTable
                Me.pf1_p4_resp_Combo.DisplayMember = "StaffName"
                Me.pf1_p4_resp_Combo.ValueMember = "StaffKey"
                SchedResp()
                '* 28 obj_key,
                '* 29 sched_key
                Me.DataGrid2.ReadOnly = True
                Me.DataGrid2.Enabled = True
                Me.DataGrid2.AllowNavigation = True
                Me.g2Insert.Enabled = permitted("Schedule", "Insert")
                Me.g2Edit.Enabled = permitted("Schedule", "Update")
                Me.g2Delete.Enabled = permitted("Schedule", "Delete")
                SchedEnabler(False)
            End If

        End If
        If TabCount > 0 Then
            Me.TabControl2.SelectedIndex = 0
            'Me.TabPage5.BringToFront()
        End If
        inload = False
        MyBase.btnSpellChkr.Enabled = False
    End Sub
    'Private Sub FormOK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormOK.Click
    Public Overrides Sub OnOkClick(ByVal e As System.EventArgs)
        Try
            Me.BindingContext(dsTrainObj.Tables("TrainObj")).EndCurrentEdit()
            'daStaff.Update(dsStaff.Tables("Staff"))
        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OKOnly)
        End Try
        Try
            TrainObjTrans.Commit()
            SchedTrans.Commit()
        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        dsTrainObj.Clear()
        dsTrainObj.Dispose()
        dsTrainObj = Nothing
        daTrainObj.Dispose()
        daTrainObj = Nothing
        MyBase.OnOkClick(e)
    End Sub
    Public Overrides Sub OnSpellChkrClick(ByVal e As System.EventArgs)
        MyBase.OnSpellChkrClick(e)
    End Sub
    Private Sub FormApply_Click()
        Try
            Me.BindingContext(dsSched.Tables(0)).EndCurrentEdit()
        Catch ex As Exception
            MsgBox("Unable to save Schedule changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        dsSched.Tables(0).Rows(DataGrid2.CurrentRowIndex).AcceptChanges()

        Try
            Me.BindingContext(dsTrainObj.Tables("TrainObj")).EndCurrentEdit()
            'daStaff.Update(dsStaff.Tables("Staff"))
        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        '                    daSched.Fill(dsSched, "Sched")
        dsTrainObj.Tables("TrainObj").Rows(DataGrid1.CurrentRowIndex).AcceptChanges()
        Try
            TrainObjTrans.Commit()
            SchedTrans.Commit()
            TrainObjTransCommitted = True
            SchedTransCommitted = True
        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        dropconn(TrainObjConnection)
        dropconn(SchedConnection)
        dsTrainObj.Clear()
        LoadTrainObjData()
        dsSched.Clear()
        LoadSchedule()
        'Dim cm As CurrencyManager = DirectCast(Me.BindingContext(DataGrid1.DataSource, DataGrid1.DataMember), CurrencyManager)
        'cm.Refresh()
        Me.DataGrid1.Refresh()
        Me.Refresh()
        SetupProgressRadios()
        SeeRightFields()
    End Sub

    'Private Sub FormApply_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormApply.Click
    Public Overrides Sub OnApplyClick(ByVal e As System.EventArgs)
        FormApply_Click()
    End Sub
    'Private Sub FormCancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormCancel.Click
    Public Overrides Sub OnCancelClick(ByVal e As System.EventArgs)
        TrainObjTrans.Rollback()
        SchedTrans.Rollback()
        dsTrainObj.Clear()
        dsTrainObj.Dispose()
        dsTrainObj = Nothing
        daTrainObj.Dispose()
        daTrainObj = Nothing
        dsSched.Clear()
        dsSched.Dispose()
        dsSched = Nothing
        daSched.Dispose()
        daSched = Nothing
        MyBase.OnCancelClick(e)
    End Sub
    Private Sub enabler(ByVal param As Boolean)
        With Me
            '.DataGrid2.ReadOnly = True
            '.DataGrid2.AllowNavigation = True
            '.DataGrid2.Enabled = True
            .DataGrid1.ReadOnly = Not param
            .DataGrid1.AllowNavigation = Not param
            .DataGrid1.Enabled = Not param
            ' Page 2
            .pf1_p2_Edit1.Enabled = True
            .pf1_p2_Edit1.ReadOnly = Not param
            If .pf1_p2_Edit1.ReadOnly Then
                .pf1_p3_Label3.ForeColor = DisabledForeColor
                .pf1_p2_Edit1.BackColor = DisabledBackColor
                .pf1_p2_Edit1.ForeColor = DisabledForeColor
            Else
                .pf1_p3_Label3.ForeColor = ActiveForeColor
                .pf1_p2_Edit1.BackColor = ActiveBackColor
                .pf1_p2_Edit1.ForeColor = ActiveForeColor
            End If
            .pf1_p2_Edit2.Enabled = param
            .pf1_p2_OptionGroup1.Enabled = param
            .pf1_p2_OptionGroup2.Enabled = param
            .pf1_p2_OptionGroup3.Enabled = param
            .pf1_p2_OptionGroup4.Enabled = param
            .pf1_p2_og1_Option1.Enabled = param
            .pf1_p2_og1_Option2.Enabled = param
            .pf1_p2_og2_Option1.Enabled = param
            .pf1_p2_og2_Option2.Enabled = param
            .pf1_p2_og3_Option1.Enabled = param
            .pf1_p2_og3_Option2.Enabled = param
            .pf1_p2_og3_Option3.Enabled = param
            .pf1_p2_og4_Option1.Enabled = param
            .pf1_p2_og4_Option2.Enabled = param
            .pf1_p2_Text1.Enabled = param
            ' Page 3
            .pf1_p3_Check1.Enabled = param
            .pf1_p3_Check2.Enabled = param
            .pf1_p3_Check3.Enabled = param
            .pf1_p3_Check4.Enabled = param
            .pf1_p3_Combo1.Enabled = param
            .pf1_p3_Combo2.Enabled = param
            .pf1_p3_Combo3.Enabled = param
            .pf1_p3_Edit1.Enabled = param
            .pf1_p3_Pickfly1.Enabled = param
            .pf1_p3_Spinner1.Enabled = param
            .pf1_p3_Text1.Enabled = param
            .pf1_p3_Text2.Enabled = param
            .pf1_p3_Text3.Enabled = param
            .pf1_p3_Text4.Enabled = param
            .pf1_p3_Text5.Enabled = param
            .pf1_p3_Text6.Enabled = param
            ' Page 1
            .pf1_p1_Text1.Enabled = param
            .pf1_p1_Text3.Enabled = param
            .pf1_p1_Text4.Enabled = param
            .pf1_p1_Text5.Enabled = param
            .pf1_p1_Text6.Enabled = param
            .pf1_p1_Combo2.Enabled = param
            If TabCount > 0 Then
                .pf2_p1_Edit1.Visible = True
                .pf2_p1_Edit1.ReadOnly = Not param
                If .pf2_p1_Edit1.ReadOnly Then
                    .pf2_p1_Edit1.BackColor = DisabledBackColor
                    .pf2_p1_Edit1.ForeColor = DisabledForeColor
                Else
                    .pf2_p1_Edit1.BackColor = ActiveBackColor
                    .pf2_p1_Edit1.ForeColor = ActiveForeColor
                End If
                .Edit1.Enabled = False
                .Edit1.Visible = False
                '.pf2_p1_Edit1.Enabled = param
                If TabCount > 1 Then
                    .pf2_p2_Edit1.Visible = True
                    .pf2_p2_Edit1.ReadOnly = Not param
                    If .pf2_p2_Edit1.ReadOnly Then
                        .pf2_p2_Edit1.BackColor = DisabledBackColor
                        .pf2_p2_Edit1.ForeColor = DisabledForeColor
                    Else
                        .pf2_p2_Edit1.BackColor = ActiveBackColor
                        .pf2_p2_Edit1.ForeColor = ActiveForeColor
                    End If
                    If TabCount > 2 Then
                        .pf2_p3_Edit1.Visible = True
                        .pf2_p3_Edit1.ReadOnly = Not param
                        If .pf2_p3_Edit1.ReadOnly Then
                            .pf2_p3_Edit1.BackColor = DisabledBackColor
                            .pf2_p3_Edit1.ForeColor = DisabledForeColor
                        Else
                            .pf2_p3_Edit1.BackColor = ActiveBackColor
                            .pf2_p3_Edit1.ForeColor = ActiveForeColor
                        End If
                        If TabCount > 3 Then
                            .pf2_p4_Edit1.Visible = True
                            .pf2_p4_Edit1.ReadOnly = Not param
                            If .pf2_p4_Edit1.ReadOnly Then
                                .pf2_p4_Edit1.BackColor = DisabledBackColor
                                .pf2_p4_Edit1.ForeColor = DisabledForeColor
                            Else
                                .pf2_p4_Edit1.BackColor = ActiveBackColor
                                .pf2_p4_Edit1.ForeColor = ActiveForeColor
                            End If
                            If TabCount > 4 Then
                                .pf2_p5_Edit1.Visible = True
                                .pf2_p5_Edit1.ReadOnly = Not param
                                If .pf2_p5_Edit1.ReadOnly Then
                                    .pf2_p5_Edit1.BackColor = DisabledBackColor
                                    .pf2_p5_Edit1.ForeColor = DisabledForeColor
                                Else
                                    .pf2_p5_Edit1.BackColor = ActiveBackColor
                                    .pf2_p5_Edit1.ForeColor = ActiveForeColor
                                End If
                                If TabCount > 5 Then
                                    .pf2_p6_Edit1.Visible = True
                                    .pf2_p6_Edit1.ReadOnly = Not param
                                    If .pf2_p6_Edit1.ReadOnly Then
                                        .pf2_p6_Edit1.BackColor = DisabledBackColor
                                        .pf2_p6_Edit1.ForeColor = DisabledForeColor
                                    Else
                                        .pf2_p6_Edit1.BackColor = ActiveBackColor
                                        .pf2_p6_Edit1.ForeColor = ActiveForeColor
                                    End If
                                    If TabCount > 6 Then
                                        .pf2_p7_Edit1.Visible = True
                                        .pf2_p7_Edit1.ReadOnly = Not param
                                        If .pf2_p7_Edit1.ReadOnly Then
                                            .pf2_p7_Edit1.BackColor = DisabledBackColor
                                            .pf2_p7_Edit1.ForeColor = DisabledForeColor
                                        Else
                                            .pf2_p7_Edit1.BackColor = ActiveBackColor
                                            .pf2_p7_Edit1.ForeColor = ActiveForeColor
                                        End If
                                        If TabCount > 7 Then
                                            .pf2_p8_Edit1.Visible = True
                                            .pf2_p8_Edit1.ReadOnly = Not param
                                            If .pf2_p8_Edit1.ReadOnly Then
                                                .pf2_p8_Edit1.BackColor = DisabledBackColor
                                                .pf2_p8_Edit1.ForeColor = DisabledForeColor
                                            Else
                                                .pf2_p8_Edit1.BackColor = ActiveBackColor
                                                .pf2_p8_Edit1.ForeColor = ActiveForeColor
                                            End If
                                        Else
                                            .pf2_p8_Edit1.Enabled = False
                                        End If
                                    Else
                                        .pf2_p7_Edit1.Enabled = False
                                    End If
                                Else
                                    .pf2_p6_Edit1.Enabled = False
                                End If
                            Else
                                .pf2_p5_Edit1.Enabled = False
                                .pf2_p6_Edit1.Enabled = False
                            End If
                        Else
                            .pf2_p4_Edit1.Enabled = False
                            .pf2_p5_Edit1.Enabled = False
                            .pf2_p6_Edit1.Enabled = False
                        End If
                    Else
                        .pf2_p3_Edit1.Enabled = False
                        .pf2_p4_Edit1.Enabled = False
                        .pf2_p5_Edit1.Enabled = False
                        .pf2_p6_Edit1.Enabled = False
                    End If
                Else
                    .pf2_p2_Edit1.Enabled = False
                    .pf2_p3_Edit1.Enabled = False
                    .pf2_p4_Edit1.Enabled = False
                    .pf2_p5_Edit1.Enabled = False
                    .pf2_p6_Edit1.Enabled = False
                End If
            Else
                .Edit1.ReadOnly = Not param
                If .Edit1.ReadOnly Then
                    .Edit1.BackColor = DisabledBackColor
                    .Edit1.ForeColor = DisabledForeColor
                Else
                    .Edit1.BackColor = ActiveBackColor
                    .Edit1.ForeColor = ActiveForeColor
                End If
                .pf2_p1_Edit1.Enabled = False
                .pf2_p2_Edit1.Enabled = False
                .pf2_p3_Edit1.Enabled = False
                .pf2_p4_Edit1.Enabled = False
                .pf2_p5_Edit1.Enabled = False
                .pf2_p6_Edit1.Enabled = False
                .pf2_p1_Edit1.Visible = False
                .pf2_p2_Edit1.Visible = False
                .pf2_p3_Edit1.Visible = False
                .pf2_p4_Edit1.Visible = False
                .pf2_p5_Edit1.Visible = False
                .pf2_p6_Edit1.Visible = False
            End If
        End With
    End Sub
    Private Sub cyclerefresh()
        If Me.pf1_p3_Combo1.Text = "Day" Or Me.pf1_p3_Combo1.Text = "Days" Then
            dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(18) = Me.pf1_p3_Spinner1.Value 'thisform.gsel1.dataray[thisform.gsel1.list.listindex,19]=.spinner1.value
            dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(17) = 0 'thisform.gsel1.dataray[thisform.gsel1.list.listindex,18]=0
        Else
            dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(17) = Me.pf1_p3_Spinner1.Value 'Text 'thisform.gsel1.dataray[thisform.gsel1.list.listindex,18]=.spinner1.value
            dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(18) = 0 'thisform.gsel1.dataray[thisform.gsel1.list.listindex,19]=0
        End If
    End Sub
    Private Sub cycleme()
        With Me
            'With thisform.pageframe1.page3
            If clearspin Then
                .pf1_p3_Combo1.Text = ""
                ReDim MonDays(3)
                MonDays(0) = "Month"
                MonDays(1) = "Months"
                MonDays(2) = "Day"
                MonDays(3) = "Days"
                .pf1_p3_Combo1.DataSource = MonDays
                .pf1_p3_Spinner1.Value = 0
                clearspin = False
                '	  17.	evalmon,
                '	  18.	evalday,
            ElseIf dsTrainObj.Tables("TrainObj").Rows.Count = 0 Or .DataGrid1.CurrentRowIndex < 0 Then 'thisform.gsel1.rowcount==0 .or. thisform.gsel1.list.listindex==0
                .pf1_p3_Combo1.Text = ""
                ReDim MonDays(3)
                MonDays(0) = "Month"
                MonDays(1) = "Months"
                MonDays(2) = "Day"
                MonDays(3) = "Days"
                .pf1_p3_Combo1.DataSource = MonDays
                .pf1_p3_Spinner1.Value = 0
            ElseIf dsTrainObj.Tables("TrainObj").Rows(.DataGrid1.CurrentRowIndex)(18) < 0 _
            And dsTrainObj.Tables("TrainObj").Rows(.DataGrid1.CurrentRowIndex)(17) > 0 Then
                'elseif thisform.gsel1.dataray[thisform.gsel1.list.listindex,19]==0 and  thisform.gsel1.dataray[thisform.gsel1.list.listindex,18]>0
                ReDim MonDays(1)
                If dsTrainObj.Tables("TrainObj").Rows(.DataGrid1.CurrentRowIndex)(18) = 1 Then 'thisform.gsel1.dataray[thisform.gsel1.list.listindex,18]==1
                    MonDays(0) = "Month"
                    MonDays(1) = "Day"
                    .pf1_p3_Combo1.DataSource = MonDays
                    .pf1_p3_Combo1.SelectedIndex = 0
                Else
                    MonDays(0) = "Months"
                    MonDays(1) = "Days"
                    .pf1_p3_Combo1.DataSource = MonDays
                    .pf1_p3_Combo1.SelectedIndex = 0
                End If
                .pf1_p3_Spinner1.Value = dsTrainObj.Tables("TrainObj").Rows(.DataGrid1.CurrentRowIndex)(17) 'thisform.gsel1.dataray[thisform.gsel1.list.listindex,18]
            ElseIf dsTrainObj.Tables("TrainObj").Rows(.DataGrid1.CurrentRowIndex)(17) < 0 And dsTrainObj.Tables("TrainObj").Rows(.DataGrid1.CurrentRowIndex)(18) > 0 Then
                'elseif thisform.gsel1.dataray[thisform.gsel1.list.listindex,18]==0 and  thisform.gsel1.dataray[thisform.gsel1.list.listindex,19]>0
                ReDim MonDays(1)
                If dsTrainObj.Tables("TrainObj").Rows(.DataGrid1.CurrentRowIndex)(18) = 1 Then 'thisform.gsel1.dataray[thisform.gsel1.list.listindex,19]==1
                    MonDays(0) = "Month"
                    MonDays(1) = "Day"
                    .pf1_p3_Combo1.DataSource = MonDays
                    .pf1_p3_Combo1.SelectedIndex = 1
                Else
                    MonDays(0) = "Months"
                    MonDays(1) = "Days"
                    .pf1_p3_Combo1.DataSource = MonDays
                    .pf1_p3_Combo1.SelectedIndex = 1
                End If
                .pf1_p3_Spinner1.Value = dsTrainObj.Tables("TrainObj").Rows(.DataGrid1.CurrentRowIndex)(18) 'thisform.gsel1.dataray[thisform.gsel1.list.listindex,19]
            Else
                .pf1_p3_Combo1.Text = ""
                ReDim MonDays(3)
                MonDays(0) = "Month"
                MonDays(1) = "Months"
                MonDays(2) = "Day"
                MonDays(3) = "Days"
                Try
                    .pf1_p3_Combo1.DataSource = MonDays
                Catch ex As Exception
                    MsgBox("Error! - " & ex.Message)
                End Try
            End If
        End With


    End Sub
    Private Sub SchedResp()
        Dim z As Integer
        If dsSched.Tables("Sched").Rows.Count > 0 Then
            Dim stafdex As Integer = -1
            Dim StaffRow As DataRow
            Dim StaffFound As Boolean = False
            For Each StaffRow In AllStaffTable.Rows
                stafdex = stafdex + 1
                If StaffRow("StaffKey") = dsSched.Tables("Sched").Rows(DataGrid2.CurrentRowIndex)(27) Then
                    StaffFound = True
                    Exit For
                End If
            Next
            If StaffFound And stafdex > 0 Then
                Me.pf1_p4_resp_Combo.SelectedIndex = stafdex
            Else
                Me.pf1_p4_resp_Combo.SelectedIndex = -1
            End If
        End If


    End Sub
    Private Sub respandgoal()
        'With thisform.gsel1
        If dsTrainObj.Tables("TrainObj").Rows.Count > 0 Then '.rowcount>0 and  .list.listindex>0

            '*--< Get responsible staff member from staff array via key
            Dim stafdex As Integer = -1
            Dim StaffRow As DataRow
            Dim StaffFound As Boolean = False
            For Each StaffRow In AllStaffTable.Rows
                'For z = 0 To allStaff.GetUpperBound(0)
                'If allStaff(z, 1) = dsTrainObj.Tables("TrainObj").Rows(DataGrid1.CurrentRowIndex)(28) Then
                stafdex = stafdex + 1
                If StaffRow("StaffKey") = dsTrainObj.Tables("TrainObj").Rows(DataGrid1.CurrentRowIndex)(28) Then
                    StaffFound = True
                    Exit For
                End If
            Next
            'With thisform.pageframe1.page3
            If StaffFound And stafdex > 0 Then
                'stafrow = asubs(allStaff, stafdex, 1)
                Me.pf1_p3_Combo2.SelectedIndex = stafdex
            Else
                Me.pf1_p3_Combo2.SelectedIndex = -1
            End If '&& stafdex>0
            'end with
        End If

    End Sub
    Private Sub SetupProgressRadios()
        If dsTrainObj.Tables("TrainObj").Rows.Count > 0 Then
            If dsTrainObj.Tables("TrainObj").Rows(Math.Max(0, Me.DataGrid1.CurrentRowIndex))(8) = 1 Then
                Me.pf1_p2_og1_Option1.Checked = True
            ElseIf dsTrainObj.Tables("TrainObj").Rows(Math.Max(0, Me.DataGrid1.CurrentRowIndex))(8) = 2 Then
                Me.pf1_p2_og1_Option2.Checked = True
            End If
            If dsTrainObj.Tables("TrainObj").Rows(Math.Max(0, Me.DataGrid1.CurrentRowIndex))(14) = 1 Then
                Me.pf1_p2_og2_Option1.Checked = True
            ElseIf dsTrainObj.Tables("TrainObj").Rows(Math.Max(0, Me.DataGrid1.CurrentRowIndex))(14) = 2 Then
                Me.pf1_p2_og2_Option2.Checked = True
            End If
            If dsTrainObj.Tables("TrainObj").Rows(Math.Max(0, Me.DataGrid1.CurrentRowIndex))(13) = 1 Then
                Me.pf1_p2_og3_Option1.Checked = True
            ElseIf dsTrainObj.Tables("TrainObj").Rows(Math.Max(0, Me.DataGrid1.CurrentRowIndex))(13) = 2 Then
                Me.pf1_p2_og3_Option2.Checked = True
            ElseIf dsTrainObj.Tables("TrainObj").Rows(Math.Max(0, Me.DataGrid1.CurrentRowIndex))(13) = 3 Then
                Me.pf1_p2_og3_Option3.Checked = True
            End If
            If dsTrainObj.Tables("TrainObj").Rows(Math.Max(0, Me.DataGrid1.CurrentRowIndex))(10) = 1 Then
                Me.pf1_p2_og4_Option1.Checked = True
            ElseIf dsTrainObj.Tables("TrainObj").Rows(Math.Max(0, Me.DataGrid1.CurrentRowIndex))(10) = 0 Then
                Me.pf1_p2_og4_Option2.Checked = True
            End If
        End If
    End Sub
    Private Sub SeeRightFields()
        If dsTrainObj.Tables("TrainObj").Rows.Count > 0 Then
            If TabCount > 1 Then
                Me.Edit1.Enabled = False
                Me.Edit1.Visible = False
                Me.TabControl2.Visible = True
                Me.TabControl2.Enabled = True
            Else
                Me.Edit1.Enabled = True
                Me.Edit1.Visible = True
                Me.TabControl2.Visible = False
                Me.TabControl2.Enabled = False
            End If
            With Me
                If dsTrainObj.Tables("TrainObj").Rows(.DataGrid1.CurrentRowIndex)(8) = 1 Then 'thisform.gsel1.dataray[max(1,thisform.gsel1.list.listindex),9]=1 then '&&and  thisform.gsel1.dataray[max(1,thisform.gsel1.list.listindex),11]=false
                    '.edit1.controlsource = "thisform.gsel1.dataray[max(1,thisform.gsel1.list.listindex),12]"
                    .pf1_p2_Edit1.DataBindings.Clear()
                    .pf1_p2_Edit1.DataBindings.Add("Text", dsTrainObj, "TrainObj.taskanal") '	11.	taskanal,
                    .pf1_p3_Check2.Text = "Specify Target Count"
                    .pf1_p3_Label5.Text = "Count"
                ElseIf dsTrainObj.Tables("TrainObj").Rows(.DataGrid1.CurrentRowIndex)(13) = 2 Or dsTrainObj.Tables("TrainObj").Rows(.DataGrid1.CurrentRowIndex)(13) = 3 Then 'thisform.gsel1.dataray[max(1,thisform.gsel1.list.listindex),14]=2 .or. thisform.gsel1.dataray[max(1,thisform.gsel1.list.listindex),14]=3 then
                    '              .edit1.controlsource = "thisform.gsel1.dataray[max(1,thisform.gsel1.list.listindex),31]"
                    .pf1_p2_Edit1.DataBindings.Clear()
                    .pf1_p2_Edit1.DataBindings.Add("Text", dsTrainObj, "TrainObj.progsteps") '	30.	progsteps,
                    .pf1_p3_Check2.Text = "Specify Target Step"
                    .pf1_p3_Label5.Text = "Step"
                Else
                    '.edit1.controlsource = "thisform.gsel1.dataray[max(1,thisform.gsel1.list.listindex),12]"
                    .pf1_p2_Edit1.DataBindings.Clear()
                    .pf1_p2_Edit1.DataBindings.Add("Text", dsTrainObj, "TrainObj.taskanal") '	11.	taskanal,
                    .pf1_p3_Check2.Text = "Specify Target Percentage"
                    .pf1_p3_Label5.Text = "Percentage"
                End If
                .pf1_p2_Edit1.Refresh()
                If dsTrainObj.Tables("TrainObj").Rows(.DataGrid1.CurrentRowIndex)(10) = 1 Then 'thisform.gsel1.dataray[max(1,thisform.gsel1.list.listindex),11]
                    '.optiongroup4.value = 1
                    .pf1_p2_og4_Option1.Checked = True
                    .pf1_p2_og4_Option2.Checked = False
                Else
                    '.optiongroup4.value = 2
                    .pf1_p2_og4_Option1.Checked = False
                    .pf1_p2_og4_Option2.Checked = True
                End If
                .pf1_p2_OptionGroup3.Text = "Work on:"
                '.edit1.height = .edit2.height * 85 / 91
                If .pf1_p2_og1_Option1.Checked Then                                   '.optiongroup1.value = 1 
                    .pf1_p2_OptionGroup3.Visible = False                                  '.optiongroup3.visible=false
                    '.label2.visible=false
                    .pf1_p2_OptionGroup2.Visible = False                                  '.optiongroup2.visible=false
                    .pf1_p2_OptionGroup4.Visible = True                                   '.optiongroup4.visible=true
                    '.label4.visible=true
                    .pf1_p2_label7.Visible = False                                     '.label7.visible=false
                    .pf1_p2_Text1.Visible = True                                       '.text1.visible=true
                    .pf1_p2_label3.Visible = True                                      '.label3.visible=true
                    If .pf1_p2_og4_Option2.Checked Then                               'If .optiongroup4.value = 2 Then
                        .pf1_p2_label8.Visible = True                                 '.label8.visible=true
                        .pf1_p2_label8.Text = "For each ABC Factor, "                 '.label8.caption = "For each ABC Factor, "
                        .pf1_p2_label9.Visible = True                                 '.label9.visible=true
                        .pf1_p2_label9.Text = "choose one of these answers"           '.label9.caption = "choose one of these answers"
                        .pf1_p2_label10.Visible = True                                 '.label10.visible=true
                        .pf1_p2_label10.Text = "Optional ABC Factors, one per line"    '.label10.caption = "Optional ABC Factors, one per line"
                        .Edit1.Top = .pf1_p2_OptionGroup3.Top                             '.edit1.top = .optiongroup3.top
                        '.edit1.height = .edit2.height * 76 / 91
                        .Edit1.Visible = True
                        .pf1_p2_Edit2.Visible = True
                    Else
                        .pf1_p2_label8.Visible = False                                 '.label8.visible=false
                        .pf1_p2_label9.Visible = False                                 '.label9.visible=false
                        .pf1_p2_label10.Visible = False                                 '.label10.visible=false
                        .pf1_p2_Edit1.Top = .pf1_p2_Text1.Top
                        .pf1_p2_Edit1.Visible = False
                        .pf1_p2_Edit2.Visible = False
                    End If
                ElseIf .pf1_p2_og1_Option2.Checked Then '.optiongroup1.value = 2 
                    .pf1_p2_Edit1.Top = .pf1_p2_Text1.Top
                    .pf1_p2_OptionGroup4.Visible = False
                    '.pf1_p2_label4.visible = False
                    .pf1_p2_Text1.Visible = False
                    .pf1_p2_label3.Visible = False
                    .pf1_p2_label7.Visible = True
                    .pf1_p2_Edit1.Visible = True
                    .pf1_p2_label8.Visible = False
                    .pf1_p2_label9.Visible = False
                    .pf1_p2_Edit2.Visible = False
                    .pf1_p2_label10.Visible = False
                    If Not dsTrainObj.Tables("TrainObj").Rows(.DataGrid1.CurrentRowIndex)(30).trim = "" Then
                        'If "" <> .pf1_p2_Edit1.Text.Trim And Not .pf1_p2_Edit1.Text.Trim = "pf1_p2_Edit1" Then
                        .pf1_p2_OptionGroup3.Visible = True
                        If .pf1_p2_og3_Option1.Checked Or .pf1_p2_og3_Option2.Checked Or .pf1_p2_og3_Option3.Checked Then
                            If .pf1_p2_og3_Option1.Checked Then '.optiongroup3.value = 1 Then
                                '          .label2.visible=true
                                .pf1_p2_OptionGroup2.Visible = True
                            Else
                                '          .label2.visible=false
                                .pf1_p2_OptionGroup2.Visible = False
                            End If
                            If (.pf1_p2_og2_Option1.Checked Or .pf1_p2_og2_Option2.Checked) _
                            And .pf1_p2_og3_Option1.Checked Then '.pf1_p2_OptionGroup2.value > 0 And .pf1_p2_OptionGroup3.value = 1 Then
                                .pf1_p2_Edit2.Visible = True
                                .pf1_p2_label9.Visible = True
                                .pf1_p2_label8.Visible = True
                            Else
                                .pf1_p2_Edit2.Visible = False
                                .pf1_p2_label9.Visible = False
                                .pf1_p2_label8.Visible = False
                            End If
                        Else
                            '        .label2.visible=false
                            .pf1_p2_OptionGroup2.Visible = False
                        End If
                    Else
                        '.pf1_p2_label2.visible = False
                        .pf1_p2_OptionGroup2.Visible = False
                        '.pf1_p2_pf1_p2_label10.visible = False
                        .pf1_p2_OptionGroup3.Visible = True '&& was false
                    End If
                Else
                    .pf1_p2_Edit1.Top = .pf1_p2_Text1.Top
                    .pf1_p2_label10.Visible = False
                    .pf1_p2_label7.Visible = False
                    .pf1_p2_label9.Visible = False
                    .pf1_p2_OptionGroup3.Visible = False
                    '.pf1_p2_label2.visible = False
                    .pf1_p2_OptionGroup2.Visible = False
                    .pf1_p2_Edit1.Visible = False
                    .pf1_p2_Edit2.Visible = False
                    .pf1_p2_OptionGroup4.Visible = False
                    '.pf1_p2_label4.visible = False
                    .pf1_p2_label7.Visible = False
                    .pf1_p2_Text1.Visible = False
                    .pf1_p2_label3.Visible = False
                End If

                'With thisform.pageframe1
                If TabControl1.SelectedTab.Name.Trim Is "TabPage1" Then '.activepage = 1 Then
                    .pf1_p1_Text3.Focus()
                ElseIf TabControl1.SelectedTab.Name.Trim Is "TabPage2" Then '.activepage = 2 Then
                    If .pf1_p2_og1_Option2.Checked Then
                        .pf1_p2_og1_Option2.Focus()
                    Else
                        .pf1_p2_og1_Option1.Focus()
                    End If
                ElseIf TabControl1.SelectedTab.Name.Trim Is "TabPage3" Then '.activepage = 3
                    .pf1_p3_Spinner1.Focus() '.page3.spinner1.setfocus()
                ElseIf TabControl1.SelectedTab.Name.Trim Is "TabPage4" Then '.activepage = 4
                    .DataGrid2.Focus() '.page4.gsel7.list.setfocus()
                End If
            End With
        End If
    End Sub
    Private Sub GetTabLabels()
        Dim daTabs As New OdbcDataAdapter
        Dim dsTabs As New DataSet
        Dim recover As Boolean
        Dim tq As String
        recover = False
        GetTabConn()
        'oTabLabels.open("select tabprompt, tabseq from screenprompt where upper(screen_id) = 'TRAINOBJ' and tabseq between 1 and 6 order by tabseq", , 1, 3)
        tq = "select tabprompt, tabseq from screenprompt where upper(screen_id) = 'TRAINOBJ' and tabseq between 1 and 6 order by tabseq"
        Try
            TabCmd.CommandText = tq
            daTabs.SelectCommand = TabCmd
            daTabs.Fill(dsTabs, "tabs")
        Catch ex As Exception
            recover = True
            TabCount = 0
        End Try
        If dsTabs.Tables("tabs").Rows.Count > 0 Then
            ReDim aTabLabels(0, dsTabs.Tables("tabs").Rows.Count - 1)
            TabCount = dsTabs.Tables("tabs").Rows.Count
            'Me.SuspendLayout()
            Dim TabRow As DataRow
            Dim i As Integer = 0
            For Each TabRow In dsTabs.Tables("tabs").Rows
                'i = TabRow("tabseq")
                'If i <= 6 Then
                '    TabCount = IIf(TabCount > i, TabCount, i) 'max(tabcount,i)	'&& Count Prompt defintions
                'End If
                aTabLabels(0, i) = TabRow("tabprompt").trim
                i = i + 1
            Next
            'Me.ResumeLayout()
        End If
        dsTabs.Clear()
        dsTabs.Dispose()
        dsTabs = Nothing
        daTabs.Dispose()
        daTabs = Nothing
        dropconn(TabConnection)
        If TabCount > 0 Then
            'Dim LabelCount As Integer
            'LabelCount = aTabLabels.GetUpperBound(0)
            If TabCount >= 1 Then
                Me.TabPage5.Text = aTabLabels(0, 0)
            Else
                Me.TabPage5.Text = "Unused"
                Me.TabPage5.Visible = False
                Me.TabControl2.Controls.Remove(Me.TabPage5)
            End If
            If TabCount >= 2 Then
                Me.TabPage6.Text = aTabLabels(0, 1)
            Else
                Me.TabPage6.Text = "Unused"
                Me.TabPage6.Visible = False
                Me.TabControl2.Controls.Remove(Me.TabPage6)
            End If
            If TabCount >= 3 Then
                Me.TabPage7.Text = aTabLabels(0, 2)
            Else
                Me.TabPage7.Text = "Unused"
                Me.TabPage7.Visible = False
                Me.TabControl2.Controls.Remove(Me.TabPage7)
            End If
            If TabCount >= 4 Then
                Me.TabPage8.Text = aTabLabels(0, 3)
            Else
                Me.TabPage8.Text = "Unused"
                Me.TabPage8.Visible = False
                Me.TabControl2.Controls.Remove(Me.TabPage8)
            End If
            If TabCount >= 5 Then
                Me.TabPage9.Text = aTabLabels(0, 4)
            Else
                Me.TabPage9.Text = "Unused"
                Me.TabPage9.Visible = False
                Me.TabControl2.Controls.Remove(Me.TabPage9)
            End If
            If TabCount >= 6 Then
                Me.TabPage10.Text = aTabLabels(0, 5)
            Else
                Me.TabPage10.Text = "Unused"
                Me.TabPage10.Visible = False
                Me.TabControl2.Controls.Remove(Me.TabPage10)
            End If
            If TabCount >= 7 Then
                Me.TabPage11.Text = aTabLabels(0, 6)
            Else
                Me.TabPage11.Text = "Unused"
                Me.TabPage11.Visible = False
                Me.TabControl2.Controls.Remove(Me.TabPage11)
            End If
            If TabCount >= 8 Then
                Me.TabPage12.Text = aTabLabels(0, 7)
            Else
                Me.TabPage12.Text = "Unused"
                Me.TabPage12.Visible = False
                Me.TabControl2.Controls.Remove(Me.TabPage12)
            End If
        End If
    End Sub
    Private Sub LoadTrainObjData()
        'If TrainObjTransCommitted Then
        GetTrainObjConnection()
        TrainObjTrans = TrainObjConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        TrainObjCmd.Transaction = TrainObjTrans
        TrainObjTransCommitted = False
        'End If
        Dim tq As String
        '	0.	objectiv.objno,
        '	1.	progtitle,
        '	2.	condition,
        '	3.	objective,
        '	4.	criterimon,
        '	5.	criterilas,
        '	6.	criteriper,
        '	7.	strategy,
        '	8.	progmeasur,
        '	9.	data,
        '	10.	increase,
        '	11.	taskanal,
        '	12.	taskanalcount,
        '	13.	chaintype,
        '	14.	indepyesno,
        '	15.	perflevel,
        '	16.	perflevelcount,
        '	17.	evalmon,
        '	18.	evalday,
        '	19.	objectiv.startdate,
        '	20.	objectiv.target
        '	21.	objectiv.completed,
        '	22.	priority,
        '	23.	is_service,
        '	24.	usebaselin,
        '	25.	basestep,
        '	26.	usesubtarg,
        '	27.	subtarstep,
        '	28.	objectiv.resp_key,
        '	29.	objectiv.discipline,
        '	30.	progsteps,
        '	31.	progstepscount,
        '	32.	objectiv.totaltask,
        '	33.	objectiv.env_factor,
        '	34.	'' as goals.amplified,
        '	35.	'' as goals.goalno,
        '	36.	rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle as resfull,
        '	37.	objectiv.is_current,
        '	38.	objectiv.longgoal,
        '	39.	'' as goals.title, (replacint reason,)
        '	40.	objectiv.status,
        '	41.	objectiv.criteria,
        '	42.	objectiv.termdate,
        '	43.	objectiv.strategy2,
        '	44.	objectiv.strategy3,
        '	45.	objectiv.strategy4,
        '	46.	objectiv.strategy5,
        '	47.	objectiv.strategy6,
        '   48. objective.evalmethod,
        '   49. objective.hasprogram,
        '   50. objective.revfirst,
        '   51. objective.revlast,
        '	52.	objectiv.obj_key  
        If past Then
            If TabCount > 1 Then
                tq = "select objectiv.objno,progtitle,condition,objective,criterimon,criterilas,criteriper,strategy,progmeasur,data,increase,taskanal,taskanalcount,chaintype,indepyesno,perflevel,perflevelcount,evalmon,evalday,objectiv.startdate,objectiv.target"
                tq = tq + ",objectiv.completed,priority,is_service,usebaselin,basestep,usesubtarg,subtarstep,objectiv.resp_key,objectiv.discipline,progsteps,progstepscount,objectiv.totaltask,objectiv.env_factor,'' as amplified,'' as goalno,"
                tq = tq + "rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle as resfull,objectiv.is_current,objectiv.longgoal,'' as title,objectiv.status,objectiv.criteria,objectiv.termdate, "
                tq = tq + "objectiv.strategy2, objectiv.strategy3, objectiv.strategy4, objectiv.strategy5, objectiv.strategy6, "
                tq = tq + "objectiv.evalmethod, objectiv.hasprogram, objectiv.revfirst, objectiv.revlast, " '&& added for reactivation without history
                tq = tq + "objectiv.obj_key from objectiv "
                tq = tq + "left outer join staff on staff.staff_key=objectiv.resp_key where objectiv.client_key=" + LTrim(Str(openclikey)) + " and objectiv.is_current=0"
                tq = tq + " order by objectiv.objno"
            Else
                tq = "select objectiv.objno,progtitle,condition,objective,criterimon,criterilas,criteriper,strategy,progmeasur,data,increase,taskanal,taskanalcount,chaintype,indepyesno,perflevel,perflevelcount,evalmon,evalday,objectiv.startdate,objectiv.target"
                tq = tq + ",objectiv.completed,priority,is_service,usebaselin,basestep,usesubtarg,subtarstep,objectiv.resp_key,objectiv.discipline,progsteps,progstepscount,objectiv.totaltask,objectiv.env_factor,'' as amplified,'' as goalno,"
                tq = tq + "rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle as resfull,objectiv.is_current,objectiv.longgoal,'' as title,objectiv.status,objectiv.criteria,objectiv.termdate, "
                tq = tq + "'' asstrategy2, '' as strategy3, '' as strategy4, '' as strategy5, '' as strategy6, "
                tq = tq + "objectiv.evalmethod, objectiv.hasprogram, objectiv.revfirst, objectiv.revlast, " '&& added for reactivation without history
                tq = tq + "objectiv.obj_key from objectiv "
                tq = tq + "left outer join staff on staff.staff_key=objectiv.resp_key where objectiv.client_key=" + LTrim(Str(openclikey)) + " and objectiv.is_current=0"
                tq = tq + " order by objectiv.objno"
            End If
        Else
            If TabCount > 1 Then
                tq = "select objectiv.objno,progtitle,condition,objective,criterimon,criterilas,criteriper,strategy,progmeasur,data,increase,taskanal,taskanalcount,chaintype,indepyesno,perflevel,perflevelcount,evalmon,evalday,objectiv.startdate,objectiv.target"
                tq = tq + ",objectiv.completed,priority,is_service,usebaselin,basestep,usesubtarg,subtarstep,objectiv.resp_key,objectiv.discipline,progsteps,progstepscount,objectiv.totaltask,objectiv.env_factor,'' as amplified,'' as goalno,"
                tq = tq + "rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle as resfull,objectiv.is_current,objectiv.longgoal,'' as title,objectiv.status,objectiv.criteria,objectiv.termdate, "
                tq = tq + "objectiv.strategy2, objectiv.strategy3, objectiv.strategy4, objectiv.strategy5, objectiv.strategy6, "
                tq = tq + "objectiv.evalmethod, objectiv.hasprogram, objectiv.revfirst, objectiv.revlast, " '&& added for reactivation without history
                tq = tq + "objectiv.obj_key from objectiv "
                tq = tq + "left outer join staff on staff.staff_key=objectiv.resp_key where objectiv.client_key=" + LTrim(Str(openclikey)) + " and objectiv.is_current=1"
                tq = tq + " order by objectiv.objno"
            Else
                tq = "select objectiv.objno,progtitle,condition,objective,criterimon,criterilas,criteriper,strategy,progmeasur,data,increase,taskanal,taskanalcount,chaintype,indepyesno,perflevel,perflevelcount,evalmon,evalday,objectiv.startdate,objectiv.target"
                tq = tq + ",objectiv.completed,priority,is_service,usebaselin,basestep,usesubtarg,subtarstep,objectiv.resp_key,objectiv.discipline,progsteps,progstepscount,objectiv.totaltask,objectiv.env_factor,'' as amplified,'' as goalno,"
                tq = tq + "rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle as resfull,objectiv.is_current,objectiv.longgoal,'' as title,objectiv.status,objectiv.criteria,objectiv.termdate, "
                tq = tq + "'' as strategy2, '' as strategy3, '' as strategy4, '' as strategy5, '' as strategy6, "
                tq = tq + "objectiv.evalmethod, objectiv.hasprogram, objectiv.revfirst, objectiv.revlast, " '&& added for reactivation without history
                tq = tq + "objectiv.obj_key from objectiv "
                tq = tq + "left outer join staff on staff.staff_key=objectiv.resp_key where objectiv.client_key=" + LTrim(Str(openclikey)) + " and objectiv.is_current=1"
                tq = tq + " order by objectiv.objno"
            End If
        End If
        Try
            TrainObjCmd.CommandText = tq
            daTrainObj.SelectCommand = TrainObjCmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daTrainObj)
            daTrainObj.Fill(dsTrainObj, "TrainObj")
            daTrainObj.InsertCommand = cb.GetInsertCommand()
            Try
                daTrainObj.UpdateCommand = cb.GetUpdateCommand
            Catch ex2 As Exception
                tq = "UPDATE OBJECTIV SET OBJNO = ?,PROGTITLE = ?,CONDITION = ?,OBJECTIVE = ?,CRITERIMON = ?,CRITERILAS = ?,CRITERIPER = ?,STRATEGY = ?,PROGMEASUR = ?,DATA = ?,INCREASE = ?,TASKANAL = ?,TASKANALCOUNT = ?,CHAINTYPE = ?,INDEPYESNO = ?,PERFLEVEL = ?,PERFLEVELCOUNT = ?,EVALMON = ?,EVALDAY = ?,STARTDATE = ?,TARGET = ?"
                tq = tq + ",COMPLETED = ?,PRIORITY = ?,IS_SERVICE = ?,USEBASELIN = ?,BASESTEP = ?,USESUBTARG = ?,SUBTARSTEP = ?,RESP_KEY = ?,DISCIPLINE = ?,PROGSTEPS = ?,PROGSTEPSCOUNT = ?,TOTALTASK = ?,ENV_FACTOR = ?,"
                tq = tq + "IS_CURRENT = ?,LONGGOAL = ?,STATUS = ?,CRITERIA = ?,TERMDATE = ?, "
                If TabCount > 0 Then
                    tq = tq + "STRATEGY2 = ?,STRATEGY3 = ?,STRATEGY4 = ?,STRATEGY5 = ?,STRATEGY6 = ?, "
                End If
                tq = tq + "EVALMETHOD = ?,HASPROGRAM = ?,REVFIRST = ?,REVLAST = ? " '&& added for reactivation without history
                tq = tq + "WHERE OBJ_KEY  = ?"
                daTrainObj.UpdateCommand = New OdbcCommand(tq, TrainObjConnection)
                'OBJNO = ?,
                daTrainObj.UpdateCommand.Parameters.Add("@OBJNO", OdbcType.Char)
                daTrainObj.UpdateCommand.Parameters(0).SourceColumn = "OBJNO"
                'PROGTITLE = ?,
                daTrainObj.UpdateCommand.Parameters.Add("@PROGTITLE", OdbcType.Char)
                daTrainObj.UpdateCommand.Parameters(1).SourceColumn = "PROGTITLE"
                'CONDITION = ?,
                daTrainObj.UpdateCommand.Parameters.Add("@CONDITION", OdbcType.Char)
                daTrainObj.UpdateCommand.Parameters(2).SourceColumn = "CONDITION"
                'OBJECTIVE = ?,
                daTrainObj.UpdateCommand.Parameters.Add("@OBJECTIVE", OdbcType.Char)
                daTrainObj.UpdateCommand.Parameters(3).SourceColumn = "OBJECTIVE"
                'CRITERIMON = ?,
                daTrainObj.UpdateCommand.Parameters.Add("@CRITERIMON", OdbcType.Double)
                daTrainObj.UpdateCommand.Parameters(4).SourceColumn = "CRITERIMON"
                'CRITERILAS = ?,
                daTrainObj.UpdateCommand.Parameters.Add("@CRITERILAS", OdbcType.Double)
                daTrainObj.UpdateCommand.Parameters(5).SourceColumn = "CRITERILAS"
                'CRITERIPER = ?,
                daTrainObj.UpdateCommand.Parameters.Add("@CRITERIPER", OdbcType.Char)
                daTrainObj.UpdateCommand.Parameters(6).SourceColumn = "CRITERIPER"
                'STRATEGY = ?,
                daTrainObj.UpdateCommand.Parameters.Add("@STRATEGY", OdbcType.Text)
                daTrainObj.UpdateCommand.Parameters(7).SourceColumn = "STRATEGY"
                'PROGMEASUR = ?,
                daTrainObj.UpdateCommand.Parameters.Add("@PROGMEASUR", OdbcType.SmallInt)
                daTrainObj.UpdateCommand.Parameters(8).SourceColumn = "PROGMEASUR"
                'DATA = ?,
                daTrainObj.UpdateCommand.Parameters.Add("@DATA", OdbcType.Char)
                daTrainObj.UpdateCommand.Parameters(9).SourceColumn = "DATA"
                'INCREASE = ?,
                daTrainObj.UpdateCommand.Parameters.Add("@INCREASE", OdbcType.Bit)
                daTrainObj.UpdateCommand.Parameters(10).SourceColumn = "INCREASE"
                'TASKANAL = ?,
                daTrainObj.UpdateCommand.Parameters.Add("@TASKANAL", OdbcType.Text)
                daTrainObj.UpdateCommand.Parameters(11).SourceColumn = "TASKANAL"
                'TASKANALCOUNT = ?,
                daTrainObj.UpdateCommand.Parameters.Add("@TASKANALCOUNT", OdbcType.SmallInt)
                daTrainObj.UpdateCommand.Parameters(12).SourceColumn = "TASKANALCOUNT"
                'CHAINTYPE = ?,
                daTrainObj.UpdateCommand.Parameters.Add("@CHAINTYPE", OdbcType.SmallInt)
                daTrainObj.UpdateCommand.Parameters(13).SourceColumn = "CHAINTYPE"
                'INDEPYESNO = ?,
                daTrainObj.UpdateCommand.Parameters.Add("@INDEPYESNO", OdbcType.SmallInt)
                daTrainObj.UpdateCommand.Parameters(14).SourceColumn = "INDEPYESNO"
                'PERFLEVEL = ?,
                daTrainObj.UpdateCommand.Parameters.Add("@PERFLEVEL", OdbcType.Text)
                daTrainObj.UpdateCommand.Parameters(15).SourceColumn = "PERFLEVEL"
                'PERFLEVELCOUNT = ?,
                daTrainObj.UpdateCommand.Parameters.Add("@PERFLEVELCOUNT", OdbcType.SmallInt)
                daTrainObj.UpdateCommand.Parameters(16).SourceColumn = "PERFLEVELCOUNT"
                'EVALMON = ?,
                daTrainObj.UpdateCommand.Parameters.Add("@EVALMON", OdbcType.Int)
                daTrainObj.UpdateCommand.Parameters(17).SourceColumn = "EVALMON"
                'EVALDAY = ?,
                daTrainObj.UpdateCommand.Parameters.Add("@EVALDAY", OdbcType.Int)
                daTrainObj.UpdateCommand.Parameters(18).SourceColumn = "EVALDAY"
                'STARTDATE = ?,
                daTrainObj.UpdateCommand.Parameters.Add("@STARTDATE", OdbcType.DateTime)
                daTrainObj.UpdateCommand.Parameters(19).SourceColumn = "STARTDATE"
                'TARGET = ?"
                daTrainObj.UpdateCommand.Parameters.Add("@TARGET", OdbcType.DateTime)
                daTrainObj.UpdateCommand.Parameters(20).SourceColumn = "TARGET"
                'COMPLETED = ?,
                daTrainObj.UpdateCommand.Parameters.Add("@COMPLETED", OdbcType.DateTime)
                daTrainObj.UpdateCommand.Parameters(21).SourceColumn = "COMPLETED"
                'PRIORITY = ?,
                daTrainObj.UpdateCommand.Parameters.Add("@PRIORITY", OdbcType.Bit)
                daTrainObj.UpdateCommand.Parameters(22).SourceColumn = "PRIORITY"
                'IS_SERVICE = ?,
                daTrainObj.UpdateCommand.Parameters.Add("@IS_SERVICE", OdbcType.Bit)
                daTrainObj.UpdateCommand.Parameters(23).SourceColumn = "IS_SERVICE"
                'USEBASELIN = ?,
                daTrainObj.UpdateCommand.Parameters.Add("@USEBASELIN", OdbcType.Bit)
                daTrainObj.UpdateCommand.Parameters(24).SourceColumn = "USEBASELIN"
                'BASESTEP = ?,
                daTrainObj.UpdateCommand.Parameters.Add("@BASESTEP", OdbcType.Double)
                daTrainObj.UpdateCommand.Parameters(25).SourceColumn = "BASESTEP"
                'USESUBTARG = ?,
                daTrainObj.UpdateCommand.Parameters.Add("@USESUBTARG", OdbcType.Bit)
                daTrainObj.UpdateCommand.Parameters(26).SourceColumn = "USESUBTARG"
                'SUBTARSTEP = ?,
                daTrainObj.UpdateCommand.Parameters.Add("@SUBTARSTEP", OdbcType.Double)
                daTrainObj.UpdateCommand.Parameters(27).SourceColumn = "SUBTARSTEP"
                'RESP_KEY = ?,
                daTrainObj.UpdateCommand.Parameters.Add("@RESP_KEY", OdbcType.Int)
                daTrainObj.UpdateCommand.Parameters(28).SourceColumn = "RESP_KEY"
                'DISCIPLINE = ?,
                daTrainObj.UpdateCommand.Parameters.Add("@DISCIPLINE", OdbcType.Char)
                daTrainObj.UpdateCommand.Parameters(29).SourceColumn = "DISCIPLINE"
                'PROGSTEPS = ?,
                daTrainObj.UpdateCommand.Parameters.Add("@PROGSTEPS", OdbcType.Text)
                daTrainObj.UpdateCommand.Parameters(30).SourceColumn = "PROGSTEPS"
                'PROGSTEPSCOUNT = ?,
                daTrainObj.UpdateCommand.Parameters.Add("@PROGSTEPSCOUNT", OdbcType.SmallInt)
                daTrainObj.UpdateCommand.Parameters(31).SourceColumn = "PROGSTEPSCOUNT"
                'TOTALTASK = ?,
                daTrainObj.UpdateCommand.Parameters.Add("@TOTALTASK", OdbcType.Bit)
                daTrainObj.UpdateCommand.Parameters(32).SourceColumn = "TOTALTASK"
                'ENV_FACTOR = ?,
                daTrainObj.UpdateCommand.Parameters.Add("@ENV_FACTOR", OdbcType.Bit)
                daTrainObj.UpdateCommand.Parameters(33).SourceColumn = "ENV_FACTOR"
                'IS_CURRENT = ?,
                daTrainObj.UpdateCommand.Parameters.Add("@IS_CURRENT", OdbcType.Bit)
                daTrainObj.UpdateCommand.Parameters(34).SourceColumn = "IS_CURRENT"
                'LONGGOAL = ?,
                daTrainObj.UpdateCommand.Parameters.Add("@LONGGOAL", OdbcType.Text)
                daTrainObj.UpdateCommand.Parameters(35).SourceColumn = "LONGGOAL"
                'STATUS = ?,
                daTrainObj.UpdateCommand.Parameters.Add("@STATUS", OdbcType.Char)
                daTrainObj.UpdateCommand.Parameters(36).SourceColumn = "STATUS"
                'CRITERIA = ?,
                daTrainObj.UpdateCommand.Parameters.Add("@CRITERIA", OdbcType.Char)
                daTrainObj.UpdateCommand.Parameters(37).SourceColumn = "CRITERIA"
                'TERMDATE = ?,
                daTrainObj.UpdateCommand.Parameters.Add("@TERMDATE", OdbcType.DateTime)
                daTrainObj.UpdateCommand.Parameters(38).SourceColumn = "TERMDATE"
                If (TabCount > 0) Then
                    'STRATEGY2 = ?,
                    daTrainObj.UpdateCommand.Parameters.Add("@STRATEGY2", OdbcType.Text)
                    daTrainObj.UpdateCommand.Parameters(39).SourceColumn = "STRATEGY2"
                    'STRATEGY3 = ?,
                    daTrainObj.UpdateCommand.Parameters.Add("@STRATEGY3", OdbcType.Text)
                    daTrainObj.UpdateCommand.Parameters(40).SourceColumn = "STRATEGY3"
                    'STRATEGY4 = ?,
                    daTrainObj.UpdateCommand.Parameters.Add("@STRATEGY4", OdbcType.Text)
                    daTrainObj.UpdateCommand.Parameters(41).SourceColumn = "STRATEGY4"
                    'STRATEGY5 = ?,
                    daTrainObj.UpdateCommand.Parameters.Add("@STRATEGY5", OdbcType.Text)
                    daTrainObj.UpdateCommand.Parameters(42).SourceColumn = "STRATEGY5"
                    'STRATEGY6 = ?, "
                    daTrainObj.UpdateCommand.Parameters.Add("@STRATEGY6", OdbcType.Text)
                    daTrainObj.UpdateCommand.Parameters(43).SourceColumn = "STRATEGY6"
                    'EVALMETHOD = ?,
                    daTrainObj.UpdateCommand.Parameters.Add("@EVALMETHOD", OdbcType.Char)
                    daTrainObj.UpdateCommand.Parameters(44).SourceColumn = "EVALMETHOD"
                    'HASPROGRAM = ?,
                    daTrainObj.UpdateCommand.Parameters.Add("@HASPROGRAM", OdbcType.Bit)
                    daTrainObj.UpdateCommand.Parameters(45).SourceColumn = "HASPROGRAM"
                    'REVFIRST = ?,
                    daTrainObj.UpdateCommand.Parameters.Add("@REVFIRST", OdbcType.Char)
                    daTrainObj.UpdateCommand.Parameters(46).SourceColumn = "REVFIRST"
                    'REVLAST = ?, 
                    daTrainObj.UpdateCommand.Parameters.Add("@REVLAST", OdbcType.Char)
                    daTrainObj.UpdateCommand.Parameters(47).SourceColumn = "REVLAST"
                    'WHERE OBJ_KEY  = ?
                    daTrainObj.UpdateCommand.Parameters.Add("@OBJ_KEY", OdbcType.Int)
                    daTrainObj.UpdateCommand.Parameters(48).SourceColumn = "OBJ_KEY"
                Else
                    'EVALMETHOD = ?,
                    daTrainObj.UpdateCommand.Parameters.Add("@EVALMETHOD", OdbcType.Char)
                    daTrainObj.UpdateCommand.Parameters(39).SourceColumn = "EVALMETHOD"
                    'HASPROGRAM = ?,
                    daTrainObj.UpdateCommand.Parameters.Add("@HASPROGRAM", OdbcType.Bit)
                    daTrainObj.UpdateCommand.Parameters(40).SourceColumn = "HASPROGRAM"
                    'REVFIRST = ?,
                    daTrainObj.UpdateCommand.Parameters.Add("@REVFIRST", OdbcType.Char)
                    daTrainObj.UpdateCommand.Parameters(41).SourceColumn = "REVFIRST"
                    'REVLAST = ?, 
                    daTrainObj.UpdateCommand.Parameters.Add("@REVLAST", OdbcType.Char)
                    daTrainObj.UpdateCommand.Parameters(42).SourceColumn = "REVLAST"
                    'WHERE OBJ_KEY  = ?
                    daTrainObj.UpdateCommand.Parameters.Add("@OBJ_KEY", OdbcType.Int)
                    daTrainObj.UpdateCommand.Parameters(43).SourceColumn = "OBJ_KEY"
                End If
                daTrainObj.UpdateCommand.Transaction = daTrainObj.InsertCommand.Transaction
            End Try
            'this.dontpostcol[35]=.t.
            'this.dontpostcol[36]=.t.
            'this.dontpostcol[37]=.t.
            'this.dontpostcol[40]=.t.
            'If TabCount <= 1 Then
            '  this.dontpostcol[44]=.t.
            '  this.dontpostcol[45]=.t.
            '  this.dontpostcol[46]=.t.
            '  this.dontpostcol[47]=.t.
            '  this.dontpostcol[48]=.t.
            'End If
            Try
                daTrainObj.DeleteCommand = cb.GetDeleteCommand
            Catch ex2 As Exception
                daTrainObj.DeleteCommand = New OdbcCommand("DELETE OBJECTIV WHERE OBJ_KEY = ?", TrainObjConnection)
                daTrainObj.DeleteCommand.Parameters.Add("@OBJ_KEY", OdbcType.Int)
                daTrainObj.DeleteCommand.Parameters(0).Value = "OBJ_KEY"
                daTrainObj.DeleteCommand.Transaction = daTrainObj.InsertCommand.Transaction
            End Try

        Catch ex As Exception
            MsgBox("Error: Unable to access TrainObj table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select TrainObj")
        End Try
    End Sub
    Private Sub LoadSchedule()
        '* 0  objno,
        '* 1  progtitle,
        '* 2  rtrim(staff.last)+', '+rtrim(staff.first)+' '+staff.middle AS resfull,
        '* 3  schedule.location,
        '* 4  t_time,
        '* 5  durationhr,
        '* 6  durationmn,
        '* 7  monday,
        '* 8  tuesday,
        '* 9  wednesday,
        '* 10 thursday,
        '* 11 friday,
        '* 12 saturday,
        '* 13 sunday,
        '* 14 rmonday,
        '* 15 rtuesday,
        '* 16 rwednesday,
        '* 17 rthursday, "
        '* 18 rfriday,
        '* 29 rsaturday,
        '* 20 rsunday,
        '* 21 recorddata,
        '* 22 anytime,
        '* 23 anyper,
        '* 24 ranytime,
        '* 25 ranyper,
        '* 26 t_time as bogus,
        '* 27 resp_key,
        '* 28 obj_key,
        '* 29 sched_key
        If SchedTransCommitted Then
            GetScheduleConnection()
            SchedTrans = SchedConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
            SchedCmd.Transaction = SchedTrans
            SchedTransCommitted = False
        End If
        Dim tq As String
        If permitted("SCHEDULE", "SELECT") Then
            tq = "select objectiv.objno, schedule.progtitle, rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle as resfull, schedule.location, t_time, durationhr, durationmn, monday, tuesday, wednesday, thursday, friday, "
            tq = tq + "saturday, sunday, rmonday, rtuesday, rwednesday, rthursday, rfriday, rsaturday, rsunday, recorddata, anytime, anyper, ranytime, ranyper, t_time as bogus, schedule.resp_key, schedule.obj_key, sched_key from schedule left outer "
            tq = tq + "join staff on schedule.resp_key = staff.staff_key left outer join objectiv on objectiv.obj_key = schedule.obj_key and objectiv.is_current=1 where schedule.client_key=" + openclikey.ToString.Trim + " order by t_time" 'cast(ttime as datetime)"
            ReDim objnoray(0, 1)
            objnoray(0, 0) = ""
            objnoray(0, 1) = 0
            'If VarType(oConnection) <> "O" Then
            '  do getconn
            'endif
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daSched)
            Try
                SchedCmd.CommandText = tq
                daSched.SelectCommand = SchedCmd
                daSched.Fill(dsSched, "Sched")
            Catch ex As Exception
                Try
                    tq = "select objectiv.objno, schedule.progtitle, rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle as resfull, schedule.location, t_time, durationhr, durationmn, monday, tuesday, wednesday, thursday, friday, "
                    tq = tq + "saturday, sunday, rmonday, rtuesday, rwednesday, rthursday, rfriday, rsaturday, rsunday, recorddata, anytime, anyper, ranytime, ranyper, t_time as bogus, schedule.resp_key, schedule.obj_key, sched_key from schedule left outer "
                    tq = tq + "join staff on schedule.resp_key = staff.staff_key left outer join objectiv on objectiv.obj_key = schedule.obj_key and objectiv.is_current=1 where schedule.client_key=" + Trim(Str(openclikey))
                    SchedCmd.CommandText = tq
                    daSched.SelectCommand = SchedCmd
                    daSched.Fill(dsSched, "Sched")
                Catch ex2 As Exception
                    MsgBox("Error: Unable to access Schedule table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Schedule")
                End Try
            End Try
            Try
                daSched.InsertCommand = cb.GetInsertCommand()
            Catch ex As Exception
                tq = "INSERT INTO SCHEDULE ( PROGTITLE, LOCATION, t_time, DURATIONHR, DURATIONMN, MONDAY, TUESDAY, WEDNESDAY, THURSDAY, FRIDAY, "
                tq = tq + "SATURDAY, SUNDAY, RMONDAY, RTUESDAY, RWEDNESDAY, RTHURSDAY, RFRIDAY, RSATURDAY, RSUNDAY, RECORDDATA, ANYTIME, ANYPER, RANYTIME, RANYPER, RESP_KEY, OBJ_KEY, SCHED_KEY ) "
                tq = "VALUES ( ? , ? , ? , ? , ? , ? , ? , ? , ? , ? , ? , ? , ? , ? , ? , ? , ? , ? , ? , ? , ? , ? , ? , ? , ? , ? , ? )"

                daSched.InsertCommand = New OdbcCommand(tq, SchedConnection)
                'PROGTITLE = ?,
                daSched.InsertCommand.Parameters.Add("@PROGTITLE", OdbcType.Char)
                daSched.InsertCommand.Parameters(0).SourceColumn = "PROGTITLE"
                'LOCATION = ?, 
                daSched.InsertCommand.Parameters.Add("@LOCATION", OdbcType.Char)
                daSched.InsertCommand.Parameters(1).SourceColumn = "LOCATION"
                'T_TIME = ?, 
                daSched.InsertCommand.Parameters.Add("@T_TIME", OdbcType.SmallDateTime)
                daSched.InsertCommand.Parameters(2).SourceColumn = "T_TIME"
                'DURATIONHR = ?, 
                daSched.InsertCommand.Parameters.Add("@DURATIONHR", OdbcType.SmallInt)
                daSched.InsertCommand.Parameters(3).SourceColumn = "DURATIONHR"
                'DURATIONMN = ?, 
                daSched.InsertCommand.Parameters.Add("@DURATIONMN", OdbcType.SmallInt)
                daSched.InsertCommand.Parameters(4).SourceColumn = "DURATIONMN"
                'MONDAY = ?, 
                daSched.InsertCommand.Parameters.Add("@MONDAY", OdbcType.Bit)
                daSched.InsertCommand.Parameters(5).SourceColumn = "MONDAY"
                'TUESDAY = ?, 
                daSched.InsertCommand.Parameters.Add("@TUESDAY", OdbcType.Bit)
                daSched.InsertCommand.Parameters(6).SourceColumn = "TUESDAY"
                'WEDNESDAY = ?, 
                daSched.InsertCommand.Parameters.Add("@WEDNESDAY", OdbcType.Bit)
                daSched.InsertCommand.Parameters(7).SourceColumn = "WEDNESDAY"
                'THURSDAY = ?, 
                daSched.InsertCommand.Parameters.Add("@THURSDAY", OdbcType.Bit)
                daSched.InsertCommand.Parameters(8).SourceColumn = "THURSDAY"
                'FRIDAY = ?, "
                daSched.InsertCommand.Parameters.Add("@FRIDAY", OdbcType.Bit)
                daSched.InsertCommand.Parameters(9).SourceColumn = "FRIDAY"
                'SATURDAY = ?, 
                daSched.InsertCommand.Parameters.Add("@SATURDAY", OdbcType.Bit)
                daSched.InsertCommand.Parameters(10).SourceColumn = "SATURDAY"
                'SUNDAY = ?, '
                daSched.InsertCommand.Parameters.Add("@SUNDAY", OdbcType.Bit)
                daSched.InsertCommand.Parameters(11).SourceColumn = "SUNDAY"
                'RMONDAY = ?, 
                daSched.InsertCommand.Parameters.Add("@RMONDAY", OdbcType.Bit)
                daSched.InsertCommand.Parameters(12).SourceColumn = "RMONDAY"
                'RTUESDAY = ?, 
                daSched.InsertCommand.Parameters.Add("@RTUESDAY", OdbcType.Bit)
                daSched.InsertCommand.Parameters(13).SourceColumn = "RTUESDAY"
                'RWEDNESDAY = ?, 
                daSched.InsertCommand.Parameters.Add("@RWEDNESDAY", OdbcType.Bit)
                daSched.InsertCommand.Parameters(14).SourceColumn = "RWEDNESDAY"
                'RTHURSDAY = ?, 
                daSched.InsertCommand.Parameters.Add("@RTHURSDAY", OdbcType.Bit)
                daSched.InsertCommand.Parameters(15).SourceColumn = "RTHURSDAY"
                'RFRIDAY = ?, 
                daSched.InsertCommand.Parameters.Add("@RFRIDAY", OdbcType.Bit)
                daSched.InsertCommand.Parameters(16).SourceColumn = "RFRIDAY"
                'RSATURDAY = ?, 
                daSched.InsertCommand.Parameters.Add("@RSATURDAY", OdbcType.Bit)
                daSched.InsertCommand.Parameters(17).SourceColumn = "RSATURDAY"
                'RSUNDAY = ?, 
                daSched.InsertCommand.Parameters.Add("@RSUNDAY", OdbcType.Bit)
                daSched.InsertCommand.Parameters(18).SourceColumn = "RSUNDAY"
                'RECORDDATA = ?, 
                daSched.InsertCommand.Parameters.Add("@RECORDDATA", OdbcType.Bit)
                daSched.InsertCommand.Parameters(19).SourceColumn = "RECORDDATA"
                'ANYTIME = ?, 
                daSched.InsertCommand.Parameters.Add("@ANYTIME", OdbcType.SmallInt)
                daSched.InsertCommand.Parameters(20).SourceColumn = "ANYTIME"
                'ANYPER = ?, 
                daSched.InsertCommand.Parameters.Add("@ANYPER", OdbcType.Char)
                daSched.InsertCommand.Parameters(21).SourceColumn = "ANYPER"
                'RANYTIME = ?, 
                daSched.InsertCommand.Parameters.Add("@RANYTIME", OdbcType.SmallInt)
                daSched.InsertCommand.Parameters(22).SourceColumn = "RANYTIME"
                'RANYPER = ?, 
                daSched.InsertCommand.Parameters.Add("@RANYPER", OdbcType.Char)
                daSched.InsertCommand.Parameters(23).SourceColumn = "RANYPER"
                'RESP_KEY = ?, 
                daSched.InsertCommand.Parameters.Add("@RESP_KEY", OdbcType.Int)
                daSched.InsertCommand.Parameters(24).SourceColumn = "RESP_KEY"
                'OBJ_KEY = ?"
                daSched.InsertCommand.Parameters.Add("@OBJ_KEY", OdbcType.Int)
                daSched.InsertCommand.Parameters(25).SourceColumn = "OBJ_KEY"
                'SCHED_KEY  = ?"
                daSched.InsertCommand.Parameters.Add("@SCHED_KEY", OdbcType.Int)
                daSched.InsertCommand.Parameters(26).SourceColumn = "SCHED_KEY"
                daSched.InsertCommand.Transaction = SchedTrans
            End Try
            Try
                daSched.UpdateCommand = cb.GetUpdateCommand()
            Catch ex2 As Exception
                'this.dontpostcol[1]=.t.
                'this.dontpostcol[3]=.t.
                'this.dontpostcol[27]=.t.
                tq = "UPDATE SCHEDULE SET PROGTITLE = ?,LOCATION = ?, t_time = ?, DURATIONHR = ?, DURATIONMN = ?, MONDAY = ?, TUESDAY = ?, WEDNESDAY = ?, THURSDAY = ?, FRIDAY = ?, "
                tq = tq + "SATURDAY = ?, SUNDAY = ?, RMONDAY = ?, RTUESDAY = ?, RWEDNESDAY = ?, RTHURSDAY = ?, RFRIDAY = ?, RSATURDAY = ?, RSUNDAY = ?, RECORDDATA = ?, ANYTIME = ?, ANYPER = ?, RANYTIME = ?, RANYPER = ?, RESP_KEY = ?, OBJ_KEY = ? "
                tq = tq + "WHERE  SCHED_KEY  = ?"

                daSched.UpdateCommand = New OdbcCommand(tq, SchedConnection)
                'PROGTITLE = ?,
                daSched.UpdateCommand.Parameters.Add("@PROGTITLE", OdbcType.Char)
                daSched.UpdateCommand.Parameters(0).SourceColumn = "PROGTITLE"
                'LOCATION = ?, 
                daSched.UpdateCommand.Parameters.Add("@LOCATION", OdbcType.Char)
                daSched.UpdateCommand.Parameters(1).SourceColumn = "LOCATION"
                'T_TIME = ?, 
                daSched.UpdateCommand.Parameters.Add("@T_TIME", OdbcType.SmallDateTime)
                daSched.UpdateCommand.Parameters(2).SourceColumn = "T_TIME"
                'DURATIONHR = ?, 
                daSched.UpdateCommand.Parameters.Add("@DURATIONHR", OdbcType.SmallInt)
                daSched.UpdateCommand.Parameters(3).SourceColumn = "DURATIONHR"
                'DURATIONMN = ?, 
                daSched.UpdateCommand.Parameters.Add("@DURATIONMN", OdbcType.SmallInt)
                daSched.UpdateCommand.Parameters(4).SourceColumn = "DURATIONMN"
                'MONDAY = ?, 
                daSched.UpdateCommand.Parameters.Add("@MONDAY", OdbcType.Bit)
                daSched.UpdateCommand.Parameters(5).SourceColumn = "MONDAY"
                'TUESDAY = ?, 
                daSched.UpdateCommand.Parameters.Add("@TUESDAY", OdbcType.Bit)
                daSched.UpdateCommand.Parameters(6).SourceColumn = "TUESDAY"
                'WEDNESDAY = ?, 
                daSched.UpdateCommand.Parameters.Add("@WEDNESDAY", OdbcType.Bit)
                daSched.UpdateCommand.Parameters(7).SourceColumn = "WEDNESDAY"
                'THURSDAY = ?, 
                daSched.UpdateCommand.Parameters.Add("@THURSDAY", OdbcType.Bit)
                daSched.UpdateCommand.Parameters(8).SourceColumn = "THURSDAY"
                'FRIDAY = ?, "
                daSched.UpdateCommand.Parameters.Add("@FRIDAY", OdbcType.Bit)
                daSched.UpdateCommand.Parameters(9).SourceColumn = "FRIDAY"
                'SATURDAY = ?, 
                daSched.UpdateCommand.Parameters.Add("@SATURDAY", OdbcType.Bit)
                daSched.UpdateCommand.Parameters(10).SourceColumn = "SATURDAY"
                'SUNDAY = ?, '
                daSched.UpdateCommand.Parameters.Add("@SUNDAY", OdbcType.Bit)
                daSched.UpdateCommand.Parameters(11).SourceColumn = "SUNDAY"
                'RMONDAY = ?, 
                daSched.UpdateCommand.Parameters.Add("@RMONDAY", OdbcType.Bit)
                daSched.UpdateCommand.Parameters(12).SourceColumn = "RMONDAY"
                'RTUESDAY = ?, 
                daSched.UpdateCommand.Parameters.Add("@RTUESDAY", OdbcType.Bit)
                daSched.UpdateCommand.Parameters(13).SourceColumn = "RTUESDAY"
                'RWEDNESDAY = ?, 
                daSched.UpdateCommand.Parameters.Add("@RWEDNESDAY", OdbcType.Bit)
                daSched.UpdateCommand.Parameters(14).SourceColumn = "RWEDNESDAY"
                'RTHURSDAY = ?, 
                daSched.UpdateCommand.Parameters.Add("@RTHURSDAY", OdbcType.Bit)
                daSched.UpdateCommand.Parameters(15).SourceColumn = "RTHURSDAY"
                'RFRIDAY = ?, 
                daSched.UpdateCommand.Parameters.Add("@RFRIDAY", OdbcType.Bit)
                daSched.UpdateCommand.Parameters(16).SourceColumn = "RFRIDAY"
                'RSATURDAY = ?, 
                daSched.UpdateCommand.Parameters.Add("@RSATURDAY", OdbcType.Bit)
                daSched.UpdateCommand.Parameters(17).SourceColumn = "RSATURDAY"
                'RSUNDAY = ?, 
                daSched.UpdateCommand.Parameters.Add("@RSUNDAY", OdbcType.Bit)
                daSched.UpdateCommand.Parameters(18).SourceColumn = "RSUNDAY"
                'RECORDDATA = ?, 
                daSched.UpdateCommand.Parameters.Add("@RECORDDATA", OdbcType.Bit)
                daSched.UpdateCommand.Parameters(19).SourceColumn = "RECORDDATA"
                'ANYTIME = ?, 
                daSched.UpdateCommand.Parameters.Add("@ANYTIME", OdbcType.SmallInt)
                daSched.UpdateCommand.Parameters(20).SourceColumn = "ANYTIME"
                'ANYPER = ?, 
                daSched.UpdateCommand.Parameters.Add("@ANYPER", OdbcType.Char)
                daSched.UpdateCommand.Parameters(21).SourceColumn = "ANYPER"
                'RANYTIME = ?, 
                daSched.UpdateCommand.Parameters.Add("@RANYTIME", OdbcType.SmallInt)
                daSched.UpdateCommand.Parameters(22).SourceColumn = "RANYTIME"
                'RANYPER = ?, 
                daSched.UpdateCommand.Parameters.Add("@RANYPER", OdbcType.Char)
                daSched.UpdateCommand.Parameters(23).SourceColumn = "RANYPER"
                'RESP_KEY = ?, 
                daSched.UpdateCommand.Parameters.Add("@RESP_KEY", OdbcType.Int)
                daSched.UpdateCommand.Parameters(24).SourceColumn = "RESP_KEY"
                'OBJ_KEY = ?"
                daSched.UpdateCommand.Parameters.Add("@OBJ_KEY", OdbcType.Int)
                daSched.UpdateCommand.Parameters(25).SourceColumn = "OBJ_KEY"
                'SCHED_KEY  = ?"
                daSched.UpdateCommand.Parameters.Add("@SCHED_KEY", OdbcType.Int)
                daSched.UpdateCommand.Parameters(26).SourceColumn = "SCHED_KEY"
                daSched.UpdateCommand.Transaction = daSched.InsertCommand.Transaction
            End Try
            Try
                daSched.DeleteCommand = cb.GetDeleteCommand
            Catch ex2 As Exception
                daSched.DeleteCommand = New OdbcCommand("DELETE SCHEDULE WHERE SCHED_KEY = ?", SchedConnection)
                daSched.DeleteCommand.Parameters.Add("@SCHED_KEY", OdbcType.Int)
                daSched.DeleteCommand.Parameters(0).Value = "SCHED_KEY"
                daSched.DeleteCommand.Transaction = daSched.InsertCommand.Transaction
            End Try
            If permitted("OBJECTIV", "SELECT") Then
                tq = "select objno,obj_key from objectiv where client_key=" + openclikey.ToString.Trim + " and is_current=1 order by objno"
                Try
                    SchedCmd.CommandText = tq
                    daSched.SelectCommand = SchedCmd
                    daSched.Fill(dsSched, "Objectiv")
                Catch ex As Exception
                    MsgBox("Error:  Unable to select Objectives for client " & openclikey.ToString.Trim & " " & ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Select Objectiv")
                End Try
                If dsSched.Tables("Objectiv").Rows.Count > 0 Then
                    Dim SchedObjRow As DataRow
                    ReDim objnoray(dsSched.Tables("Objectiv").Rows.Count - 1, 1)
                    Dim z As Integer = 0
                    For Each SchedObjRow In dsSched.Tables("Objectiv").Rows
                        objnoray(z, 0) = SchedObjRow("objno").trim
                        objnoray(z, 1) = SchedObjRow("obj_key")
                        z = z + 1
                    Next
                End If
                Me.TabPage4.Enabled = True
            End If
        Else
            Me.TabPage4.Enabled = False
        End If
        'dimension this.dontpostcol[this.postcols]
        'this.dontpostcol[1]=true
        'this.dontpostcol[3]=true
        'this.dontpostcol[27]=true
        'this.foreignkeycount = 1
        'declare this.foreignkeyname[1]
        'declare this.foreignkeyvalue[1]
        'this.foreignkeyname[1]="client_key"
        'this.foreignkeyvalue[1]=openclikey
        Dim k As Integer
        For k = 0 To dsSched.Tables("Sched").Rows.Count - 1
            If dsSched.Tables("Sched").Rows(k)(0).trim = Nothing Then 'Or dsSched.Tables("Sched").Rows(k)(0) = DBNull Then 'isnull(trim(this.dataray[k,1]))
                dsSched.Tables("Sched").Rows(k)(0) = ""
            End If
        Next
        'If Me.TabPage4.Visible And Not dsSched.Tables("Sched").Rows.Count = 0 Then
        '    'allstaffrow = 0
        '    'allstaffelem=ascan(allstaff,thisform.pageframe1.page4.gsel7.dataray[max(1,thisform.pageframe1.page4.gsel7.list.listindex),28])
        '    'If allstaffelem > 0 Then
        '    '    allstaffrow = asubscript(allStaff, allstaffelem, 1)
        '    'End If
        '    'thisform.pageframe1.page4.resp_combo.listindex = allstaffrow
        '    Dim z As Integer
        '    For z = 0 To allStaff.GetUpperBound(0)
        '        If dsSched.Tables("Sched").Rows(Me.DataGrid2.CurrentRowIndex)(27) = allStaff(z, 1) Then ' allstaffelem=ascan(allstaff,thisform.pageframe1.page4.gsel7.dataray[max(1,thisform.pageframe1.page4.gsel7.list.listindex),28])
        '            Me.pf1_p4_resp_Combo.SelectedIndex = z
        '            Exit For
        '        End If
        '    Next
        'End If
        If dsSched.Tables("Sched").Rows.Count = 0 Then
            Me.pf1_p4_Spinner1.Value = 0
            Me.pf1_p4_Spinner2.Value = 0
            Me.pf1_p4_mon_CheckBox1.CheckState = CheckState.Unchecked
            Me.pf1_p4_tues_CheckBox2.CheckState = CheckState.Unchecked
            Me.pf1_p4_wed_CheckBox3.CheckState = CheckState.Unchecked
            Me.pf1_p4_thur_checkbox4.CheckState = CheckState.Unchecked
            Me.pf1_p4_fri_CheckBox5.CheckState = CheckState.Unchecked
            Me.pf1_p4_sat_CheckBox6.CheckState = CheckState.Unchecked
            Me.pf1_p4_sun_CheckBox7.CheckState = CheckState.Unchecked
            Me.pf1_p4_rmon_CheckBox8.CheckState = CheckState.Unchecked
            Me.pf1_p4_rtues_CheckBox9.CheckState = CheckState.Unchecked
            Me.pf1_p4_rwed_CheckBox10.CheckState = CheckState.Unchecked
            Me.pf1_p4_rthur_CheckBox11.CheckState = CheckState.Unchecked
            Me.pf1_p4_rfri_CheckBox12.CheckState = CheckState.Unchecked
            Me.pf1_p4_rsat_CheckBox13.CheckState = CheckState.Unchecked
            Me.pf1_p4_rsun_CheckBox14.CheckState = CheckState.Unchecked
        End If

    End Sub
    Private Sub LoadScheduleLoc()
        'location, 
        'longtitle, 
        'htb, 
        'fieldd, 
        'item 
        Dim daTabs As New OdbcDataAdapter
        Dim dsTabs As New DataSet
        GetTabConn()
        Dim tq As String
        tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd='SCHEDULE.LOCATION' order by item"
        Try
            TabCmd.CommandText = tq
            daTabs.SelectCommand = TabCmd
            daTabs.Fill(dsTabs, "Sched")
        Catch ex As Exception
            MsgBox("Error: Unable to access picklist for Schedule.Location " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Picklist")
        End Try
        If dsTabs.Tables("Sched").Rows.Count > 0 Then
            ReDim schedloc(dsTabs.Tables("Sched").Rows.Count - 1)
            Dim z As Integer
            Dim SchedLocRow As DataRow
            z = 0
            For Each SchedLocRow In dsTabs.Tables("Sched").Rows
                schedloc(z) = SchedLocRow("item").trim
                z = z + 1
            Next
        End If
        dsTabs.Clear()
        dsTabs.Dispose()
        dsTabs = Nothing
        daTabs.Dispose()
        daTabs = Nothing
        dropconn(TabConnection)
    End Sub
    Private Function GetTrainObjConnection() As OdbcConnection
        Try
            TrainObjConnection.Open()
            TrainObjCmd = TrainObjConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create TrainObj Connection")
        End Try
        Return TrainObjConnection
    End Function
    Private Function GetScheduleConnection() As OdbcConnection
        Try
            SchedConnection.Open()
            SchedCmd = SchedConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Schedule Connection")
        End Try
        Return SchedConnection
    End Function
    '
    Private Function GetTabConn() As OdbcConnection
        Try
            TabConnection.Open()
            TabCmd = TabConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return TabConnection
    End Function

    Private Sub pf1_p1_Text5_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles pf1_p1_Text5.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub
    Private Sub pf1_p1_Text5_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs) Handles pf1_p1_Text5.Validating
        If Not inload Then
            If Not g1Insert.Visible Then
                If Val(Me.pf1_p1_Text5.Text.ToString.Trim) > Val(Me.pf1_p1_Text6.Text.ToString.Trim) Then
                    Me.pf1_p1_Text6.Text = Me.pf1_p1_Text5.Text
                    Me.pf1_p1_Text6.Refresh()
                End If
                If Val(Me.pf1_p1_Text5.Text.ToString.Trim) <= Val(Me.pf1_p1_Text6.Text.ToString.Trim) Or 0 = Val(Me.pf1_p1_Text6.Text.ToString.Trim) Then
                    e.Cancel = False
                Else
                    MsgBox("This value must be less than or equal to the value in the next field", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                    e.Cancel = True
                End If
            End If
        End If
    End Sub

    Private Sub pf1_p1_Text6_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles pf1_p1_Text6.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub
    Private Sub pf1_p1_Text6_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs) Handles pf1_p1_Text6.Validating
        If Not inload Then
            If Not g1Insert.Visible Then
                If Val(Me.pf1_p1_Text6.Text.ToString.Trim) < Val(Me.pf1_p1_Text5.Text.ToString.Trim) Then
                    MsgBox("This value must be greater than or equal to the value in the previous field.  Adjusting previous field", MsgBoxStyle.Information + MsgBoxStyle.OkOnly)
                    Me.pf1_p1_Text5.Text = Val(Me.pf1_p1_Text6.Text.ToString.Trim)
                    Me.pf1_p1_Text5.Refresh()
                    e.Cancel = False
                Else
                    e.Cancel = True
                End If
            End If
        End If
    End Sub
    Private Sub DataGrid1_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid1.CurrentCellChanged
        If Not inload Then
            Me.BindingContext(dsSched.Tables("Sched")).EndCurrentEdit()
            Try
                daSched.Update(dsSched.Tables("Sched"))
            Catch ex As Exception
                MsgBox("Error! - Unable to save schedule " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
        End If
        dsSched.Clear()
        LoadSchedule()
        SetupProgressRadios()
        SeeRightFields()

    End Sub

    Private Sub pf1_p2_og1_Option1_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles pf1_p2_og1_Option1.CheckedChanged
        'If g1Insert.Text = "OK" Then
        If Me.pf1_p2_og1_Option1.Checked Then
            dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(8) = 1
        ElseIf Me.pf1_p2_og1_Option2.Checked Then
            dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(8) = 2
        End If
        If Me.pf1_p2_og2_Option2.Checked And Me.pf1_p2_og3_Option1.Checked Then
            dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(32) = True
        Else
            dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(32) = False
        End If
        SeeRightFields()
    End Sub
    Private Sub pf1_p2_og1_Option2_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles pf1_p2_og1_Option2.CheckedChanged
        'If g1Insert.Text = "OK" Then
        If Me.pf1_p2_og1_Option1.Checked Then
            dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(8) = 1
        ElseIf Me.pf1_p2_og1_Option2.Checked Then
            dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(8) = 2
        End If
        If Me.pf1_p2_og2_Option2.Checked And Me.pf1_p2_og3_Option1.Checked Then
            dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(32) = True
        Else
            dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(32) = False
        End If
        SeeRightFields()
    End Sub
    'If dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(14) = 1 Then
    '    Me.pf1_p2_og2_Option1.Checked = True
    'ElseIf dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(14) = 2 Then
    '    Me.pf1_p2_og2_Option2.Checked = True
    'End If
    'If dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(13) = 1 Then
    '    Me.pf1_p2_og3_Option1.Checked = True
    'ElseIf dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(13) = 2 Then
    '    Me.pf1_p2_og3_Option2.Checked = True
    'ElseIf dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(13) = 3 Then
    '    Me.pf1_p2_og3_Option3.Checked = True
    'End If





    Private Sub pf1_p2_og2_Option1_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles pf1_p2_og2_Option1.CheckedChanged
        If Me.pf1_p2_og2_Option1.Checked Then
            dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(14) = 1
        ElseIf Me.pf1_p2_og2_Option2.Checked Then
            dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(14) = 2
        End If
        SeeRightFields()
        'with thisform.pageframe1.page2
        '  if .optiongroup2.value>0
        '    .label9.visible=true
        '    .label8.visible=true
        '    .edit2.visible=true
        '  else
        '    .label9.visible=false
        '    .label8.visible=false
        '    .edit2.visible=false
        '  endif
        'endwith
    End Sub
    Private Sub pf1_p2_og2_Option2_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles pf1_p2_og2_Option2.CheckedChanged
        If Me.pf1_p2_og2_Option1.Checked Then
            dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(14) = 1
        ElseIf Me.pf1_p2_og2_Option2.Checked Then
            dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(14) = 2
        End If
        SeeRightFields()
        'with thisform.pageframe1.page2
        '  if .optiongroup2.value>0
        '    .label9.visible=true
        '    .label8.visible=true
        '    .edit2.visible=true
        '  else
        '    .label9.visible=false
        '    .label8.visible=false
        '    .edit2.visible=false
        '  endif
        'endwith
    End Sub

    Private Sub pf1_p2_og4_Option1_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles pf1_p2_og4_Option1.CheckedChanged
        If Me.pf1_p2_og4_Option1.Checked Then
            dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(10) = 1
        ElseIf Me.pf1_p2_og4_Option2.Checked Then
            dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(10) = 0
        End If
        SeeRightFields()
    End Sub
    Private Sub pf1_p2_og4_Option2_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles pf1_p2_og4_Option2.CheckedChanged
        If Me.pf1_p2_og4_Option1.Checked Then
            dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(10) = 1
        ElseIf Me.pf1_p2_og4_Option2.Checked Then
            dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(10) = 0
        End If
        SeeRightFields()
    End Sub
    'with thisform.gsel1
    '  if .dataray[max(1,.list.listindex),14]=1 .or. .dataray[max(1,.list.listindex),9]=1
    '    sourcecol=12
    '  else
    '    sourcecol=31
    '  endif
    '  mem=thisform.pageframe1.page2.edit1.value && .dataray[.list.listindex,sourcecol]
    '  ct=0
    '  memo_size=memlines(mem)
    '  out=''
    '  _mline=0
    '  for z=1 to memo_size
    '    blankline=mline(mem,1,_mline)
    '    if ''<>trim(blankline)
    '      out=out+trim(blankline)
    '      out=out+chr(13)+chr(10)
    '      ct=ct+1
    '    endif
    '  next
    '  if ct>0
    '    out=subs(out,1,len(out)-2)
    '  endif
    '  if .dataray[.list.listindex,14]=1 .or. .dataray[max(1,.list.listindex),9]=1
    '    .dataray[.list.listindex,12]=out
    '    .dataray[max(1,.list.listindex),13]=ct
    '  else
    '    .dataray[.list.listindex,31]=out
    '    .dataray[max(1,.list.listindex),32]=ct
    '  endif
    '  this.refresh
    'endwith
    'if thisform.gsel1.list.listindex>0
    '  if this.value=1 and  this.parent.optiongroup1.value=2
    '    thisform.gsel1.dataray[thisform.gsel1.list.listindex,33]=true
    '  else
    '    thisform.gsel1.dataray[thisform.gsel1.list.listindex,33]=false
    '  endif
    'endif

    Private Sub pf1_p2_og3_Option1_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles pf1_p2_og3_Option1.CheckedChanged
        If Me.pf1_p2_og3_Option1.Checked Then
            dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(13) = 1
        ElseIf Me.pf1_p2_og3_Option2.Checked Then
            dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(13) = 2
        ElseIf Me.pf1_p2_og3_Option3.Checked Then
            dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(13) = 3
        End If
        SeeRightFields()
    End Sub
    'with thisform.gsel1
    '  if .dataray[max(1,.list.listindex),14]=1 .or. .dataray[max(1,.list.listindex),9]=1
    '    sourcecol=12
    '  else
    '    sourcecol=31
    '  endif
    '  mem=thisform.pageframe1.page2.edit1.value && .dataray[.list.listindex,sourcecol]
    '  ct=0
    '  memo_size=memlines(mem)
    '  out=''
    '  _mline=0
    '  for z=1 to memo_size
    '    blankline=mline(mem,1,_mline)
    '    if ''<>trim(blankline)
    '      out=out+trim(blankline)
    '      out=out+chr(13)+chr(10)
    '      ct=ct+1
    '    endif
    '  next
    '  if ct>0
    '    out=subs(out,1,len(out)-2)
    '  endif
    '  if .dataray[.list.listindex,14]=1 .or. .dataray[max(1,.list.listindex),9]=1
    '    .dataray[.list.listindex,12]=out
    '    .dataray[max(1,.list.listindex),13]=ct
    '  else
    '    .dataray[.list.listindex,31]=out
    '    .dataray[max(1,.list.listindex),32]=ct
    '  endif
    '  this.refresh
    'endwith
    'if thisform.gsel1.list.listindex>0
    '  if this.value=1 and  this.parent.optiongroup1.value=2
    '    thisform.gsel1.dataray[thisform.gsel1.list.listindex,33]=true
    '  else
    '    thisform.gsel1.dataray[thisform.gsel1.list.listindex,33]=false
    '  endif
    'endif
    Private Sub pf1_p2_og3_Option2_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles pf1_p2_og3_Option2.CheckedChanged
        If Me.pf1_p2_og3_Option1.Checked Then
            dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(13) = 1
        ElseIf Me.pf1_p2_og3_Option2.Checked Then
            dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(13) = 2
        ElseIf Me.pf1_p2_og3_Option3.Checked Then
            dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(13) = 3
        End If
        SeeRightFields()
    End Sub
    Private Sub pf1_p2_og3_Option3_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles pf1_p2_og3_Option3.CheckedChanged
        If Me.pf1_p2_og3_Option1.Checked Then
            dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(13) = 1
        ElseIf Me.pf1_p2_og3_Option2.Checked Then
            dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(13) = 2
        ElseIf Me.pf1_p2_og3_Option3.Checked Then
            dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(13) = 3
        End If
        SeeRightFields()
    End Sub
    Private Sub g1Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Insert.Click
        Dim NewRowDex As Integer
        With Me
            inedit = 0
            .DataGrid1.ReadOnly = False
            .DataGrid1.AllowNavigation = True
            .DataGrid1.Enabled = True
            Try
                .BindingContext(dsTrainObj.Tables("TrainObj")).EndCurrentEdit()
                .BindingContext(dsTrainObj.Tables("TrainObj")).Position = .BindingContext(dsTrainObj.Tables("TrainObj")).Count - 1
                .BindingContext(dsTrainObj.Tables("TrainObj")).AddNew()
                .BindingContext(dsTrainObj.Tables("TrainObj")).Position = .BindingContext(dsTrainObj.Tables("TrainObj")).Count - 1
                NewRowDex = .BindingContext(dsTrainObj.Tables("TrainObj")).Position
                dsTrainObj.Tables(0).Rows(NewRowDex)(0) = "" '	0.	objectiv.objno,
                dsTrainObj.Tables(0).Rows(NewRowDex)(1) = "" '	1.	progtitle,
                dsTrainObj.Tables(0).Rows(NewRowDex)(2) = "" '	2.	condition,
                dsTrainObj.Tables(0).Rows(NewRowDex)(3) = "" '	3.	objective,
                dsTrainObj.Tables(0).Rows(NewRowDex)(4) = 0 '	4.	criterimon,
                dsTrainObj.Tables(0).Rows(NewRowDex)(5) = 0 '	5.	criterilas,
                dsTrainObj.Tables(0).Rows(NewRowDex)(6) = 0 '	6.	criteriper,
                dsTrainObj.Tables(0).Rows(NewRowDex)(7) = "" '	7.	strategy,
                dsTrainObj.Tables(0).Rows(NewRowDex)(8) = 0 '	8.	progmeasur,
                dsTrainObj.Tables(0).Rows(NewRowDex)(9) = "" '	9.	data,
                dsTrainObj.Tables(0).Rows(NewRowDex)(10) = False '	10.	increase,
                dsTrainObj.Tables(0).Rows(NewRowDex)(11) = "" '	11.	taskanal,
                dsTrainObj.Tables(0).Rows(NewRowDex)(12) = 0 '	12.	taskanalcount,
                dsTrainObj.Tables(0).Rows(NewRowDex)(13) = 0 '	13.	chaintype,
                dsTrainObj.Tables(0).Rows(NewRowDex)(14) = False '	14.	indepyesno,
                dsTrainObj.Tables(0).Rows(NewRowDex)(15) = "" '	15.	perflevel,
                dsTrainObj.Tables(0).Rows(NewRowDex)(16) = 0 '	16.	perflevelcount,
                dsTrainObj.Tables(0).Rows(NewRowDex)(17) = 0 '	17.	evalmon,
                dsTrainObj.Tables(0).Rows(NewRowDex)(18) = 0 '	18.	evalday,
                dsTrainObj.Tables(0).Rows(NewRowDex)(19) = Now '	19.	objectiv.startdate,
                dsTrainObj.Tables(0).Rows(NewRowDex)(20) = DateAdd(DateInterval.Month, 1, Now) '	20.	objectiv.target
                dsTrainObj.Tables(0).Rows(NewRowDex)(21) = #1/1/1900#   '	21.	objectiv.completed,
                dsTrainObj.Tables(0).Rows(NewRowDex)(22) = False '	22.	priority,
                dsTrainObj.Tables(0).Rows(NewRowDex)(23) = False '	23.	is_service,
                dsTrainObj.Tables(0).Rows(NewRowDex)(24) = True '	24.	usebaselin,
                dsTrainObj.Tables(0).Rows(NewRowDex)(25) = 0 '	25.	basestep,
                dsTrainObj.Tables(0).Rows(NewRowDex)(26) = False '	26.	usesubtarg,
                dsTrainObj.Tables(0).Rows(NewRowDex)(27) = 0 '	27.	subtarstep,
                dsTrainObj.Tables(0).Rows(NewRowDex)(28) = userstafky '	28.	objectiv.resp_key,
                dsTrainObj.Tables(0).Rows(NewRowDex)(29) = "" '	29.	objectiv.discipline,
                dsTrainObj.Tables(0).Rows(NewRowDex)(30) = "" '	30.	progsteps,
                dsTrainObj.Tables(0).Rows(NewRowDex)(31) = 0 '	31.	progstepscount,
                dsTrainObj.Tables(0).Rows(NewRowDex)(32) = True '	32.	objectiv.totaltask,
                dsTrainObj.Tables(0).Rows(NewRowDex)(33) = False '	33.	objectiv.env_factor,
                dsTrainObj.Tables(0).Rows(NewRowDex)(34) = "" '	34.	'' as goals.amplified,
                dsTrainObj.Tables(0).Rows(NewRowDex)(35) = "" '	35.	'' as goals.goalno,
                dsTrainObj.Tables(0).Rows(NewRowDex)(36) = "" '	36.	rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle as resfull,
                Dim staffrow As DataRow
                For Each staffrow In AllStaffTable.Rows
                    If staffrow("StaffKey") = userstafky Then
                        dsTrainObj.Tables(0).Rows(NewRowDex)(36) = staffrow("StaffName") '	36.	rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle as resfull,
                        Exit For
                    End If
                Next
                dsTrainObj.Tables(0).Rows(NewRowDex)(37) = True '	37.	objectiv.is_current,
                dsTrainObj.Tables(0).Rows(NewRowDex)(38) = "" '	38.	objectiv.longgoal,
                dsTrainObj.Tables(0).Rows(NewRowDex)(39) = "" '	39.	'' as goals.title, (replacint reason,)
                dsTrainObj.Tables(0).Rows(NewRowDex)(40) = "" '	40.	objectiv.status,
                dsTrainObj.Tables(0).Rows(NewRowDex)(41) = "" '	41.	objectiv.criteria,
                dsTrainObj.Tables(0).Rows(NewRowDex)(42) = #1/1/1900#   '	42.	objectiv.termdate,
                dsTrainObj.Tables(0).Rows(NewRowDex)(43) = "" '	43.	objectiv.strategy2,
                dsTrainObj.Tables(0).Rows(NewRowDex)(44) = "" '	44.	objectiv.strategy3,
                dsTrainObj.Tables(0).Rows(NewRowDex)(45) = "" '	45.	objectiv.strategy4,
                dsTrainObj.Tables(0).Rows(NewRowDex)(46) = "" '	46.	objectiv.strategy5,
                dsTrainObj.Tables(0).Rows(NewRowDex)(47) = "" '	47.	objectiv.strategy6,
                dsTrainObj.Tables(0).Rows(NewRowDex)(48) = "" '   48. objective.evalmethod,
                dsTrainObj.Tables(0).Rows(NewRowDex)(49) = False '   49. objective.hasprogram,
                dsTrainObj.Tables(0).Rows(NewRowDex)(50) = userfirst '   50. objective.revfirst,
                dsTrainObj.Tables(0).Rows(NewRowDex)(51) = userlast '   51. objective.revlast,
                dsTrainObj.Tables(0).Rows(NewRowDex)(52) = GetaKey("TrainObj") '	52.	objectiv.obj_key 
                .DataGrid1.CurrentRowIndex = .BindingContext(dsTrainObj.Tables("TrainObj")).Count - 1
                .DataGrid1.Refresh()
                .Refresh()
                'dsTrainObj.Tables("TrainObj").Rows(.DataGrid1.CurrentRowIndex)(52) = GetaKey("TrainObj")
            Catch ex As Exception
                MsgBox("Error encountered trying to add a new row to the TrainObj dataset - " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            Dim ChooseLib As MsgBoxResult
            ChooseLib = MsgBox("Would you like to choose one from the library?", MsgBoxStyle.Question + MsgBoxStyle.YesNo)
            If ChooseLib = MsgBoxResult.Yes Then
                FromTrainObj = True
                InitSelectedProg()
                Dim ProgLibForm As New ProgLib
                ProgLibForm.ShowDialog()
                ProgLibForm.Dispose()

                dsTrainObj.Tables(0).Rows(NewRowDex)(0) = SelectedProg.ProgLibObjNo
                dsTrainObj.Tables(0).Rows(NewRowDex)(1) = SelectedProg.ProgLibProgTitle
                dsTrainObj.Tables(0).Rows(NewRowDex)(2) = SelectedProg.ProgLibCondition
                dsTrainObj.Tables(0).Rows(NewRowDex)(3) = SelectedProg.ProgLibObjective
                dsTrainObj.Tables(0).Rows(NewRowDex)(4) = SelectedProg.ProgLibCriteriMon
                dsTrainObj.Tables(0).Rows(NewRowDex)(5) = SelectedProg.ProgLibCriteriLas
                dsTrainObj.Tables(0).Rows(NewRowDex)(6) = SelectedProg.ProgLibCriteriPer
                dsTrainObj.Tables(0).Rows(NewRowDex)(7) = SelectedProg.ProgLibStrategy
                dsTrainObj.Tables(0).Rows(NewRowDex)(8) = SelectedProg.ProgLibProgMeasur
                dsTrainObj.Tables(0).Rows(NewRowDex)(9) = SelectedProg.ProgLibData
                dsTrainObj.Tables(0).Rows(NewRowDex)(10) = SelectedProg.ProgLibIncrease
                dsTrainObj.Tables(0).Rows(NewRowDex)(11) = SelectedProg.ProgLibTaskAnal
                dsTrainObj.Tables(0).Rows(NewRowDex)(12) = SelectedProg.ProgLibTaskAnalCount
                dsTrainObj.Tables(0).Rows(NewRowDex)(13) = SelectedProg.ProgLibChainType
                dsTrainObj.Tables(0).Rows(NewRowDex)(14) = SelectedProg.ProgLibIndepYesNo
                dsTrainObj.Tables(0).Rows(NewRowDex)(15) = SelectedProg.ProgLibPerfLevel
                dsTrainObj.Tables(0).Rows(NewRowDex)(16) = SelectedProg.ProgLibPerfLevelCount
                dsTrainObj.Tables(0).Rows(NewRowDex)(17) = SelectedProg.ProgLibEvalMon
                dsTrainObj.Tables(0).Rows(NewRowDex)(18) = SelectedProg.ProgLibEvalDay
                dsTrainObj.Tables(0).Rows(NewRowDex)(19) = SelectedProg.ProgLibStartDate
                dsTrainObj.Tables(0).Rows(NewRowDex)(20) = SelectedProg.ProgLibTarget
                dsTrainObj.Tables(0).Rows(NewRowDex)(21) = SelectedProg.ProgLibCompleted
                dsTrainObj.Tables(0).Rows(NewRowDex)(22) = SelectedProg.ProgLibPriority
                dsTrainObj.Tables(0).Rows(NewRowDex)(23) = SelectedProg.ProgLibIs_Service
                dsTrainObj.Tables(0).Rows(NewRowDex)(24) = SelectedProg.ProgLibUseBaseLin
                dsTrainObj.Tables(0).Rows(NewRowDex)(25) = SelectedProg.ProgLibBaseStep
                dsTrainObj.Tables(0).Rows(NewRowDex)(26) = SelectedProg.ProgLibUseSubTarg
                dsTrainObj.Tables(0).Rows(NewRowDex)(27) = SelectedProg.ProgLibSubTarStep
                dsTrainObj.Tables(0).Rows(NewRowDex)(28) = SelectedProg.ProgLibResp_key
                dsTrainObj.Tables(0).Rows(NewRowDex)(29) = SelectedProg.ProgLibDiscipline
                dsTrainObj.Tables(0).Rows(NewRowDex)(30) = SelectedProg.ProgLibProgSteps
                dsTrainObj.Tables(0).Rows(NewRowDex)(31) = SelectedProg.ProgLibProgStepsCount
                dsTrainObj.Tables(0).Rows(NewRowDex)(32) = SelectedProg.ProgLibTotalTask
                dsTrainObj.Tables(0).Rows(NewRowDex)(33) = SelectedProg.ProgLibEnv_factor
                dsTrainObj.Tables(0).Rows(NewRowDex)(34) = SelectedProg.ProgLibAmplified
                dsTrainObj.Tables(0).Rows(NewRowDex)(35) = SelectedProg.ProgLibGoalNo
                dsTrainObj.Tables(0).Rows(NewRowDex)(36) = SelectedProg.ProgLibResFull
                dsTrainObj.Tables(0).Rows(NewRowDex)(37) = SelectedProg.ProgLibIs_current
                dsTrainObj.Tables(0).Rows(NewRowDex)(38) = SelectedProg.ProgLibLongGoal
                dsTrainObj.Tables(0).Rows(NewRowDex)(39) = SelectedProg.ProgLibTitle
                dsTrainObj.Tables(0).Rows(NewRowDex)(40) = SelectedProg.ProgLibStatus
                dsTrainObj.Tables(0).Rows(NewRowDex)(41) = SelectedProg.ProgLibCriteria
                dsTrainObj.Tables(0).Rows(NewRowDex)(42) = SelectedProg.ProgLibTermDate
                dsTrainObj.Tables(0).Rows(NewRowDex)(43) = SelectedProg.ProgLibStrategy2
                dsTrainObj.Tables(0).Rows(NewRowDex)(44) = SelectedProg.ProgLibStrategy3
                dsTrainObj.Tables(0).Rows(NewRowDex)(45) = SelectedProg.ProgLibStrategy4
                dsTrainObj.Tables(0).Rows(NewRowDex)(46) = SelectedProg.ProgLibStrategy5
                dsTrainObj.Tables(0).Rows(NewRowDex)(47) = SelectedProg.ProgLibStrategy6
                dsTrainObj.Tables(0).Rows(NewRowDex)(48) = SelectedProg.ProgLibEvalMethod
                dsTrainObj.Tables(0).Rows(NewRowDex)(49) = SelectedProg.ProgLibHasProgram
                dsTrainObj.Tables(0).Rows(NewRowDex)(50) = SelectedProg.ProgLibRevFirst
                dsTrainObj.Tables(0).Rows(NewRowDex)(51) = SelectedProg.ProgLibRevLast
                respandgoal()
                'refreshme()
                SeeRightFields()
                InitSelectedProg()
                'proglibform.alwaysontop=.f.
                'skipvalid = False
            End If

            enabler(True)
            .DataGrid1.ReadOnly = False
            .DataGrid1.AllowNavigation = False
            .DataGrid1.Enabled = True
            .g1Delete.Enabled = False
            .g1Delete.Visible = False
            .g1Edit.Visible = False
            .g1Insert.Visible = False
            .g1Custom.Visible = False
            .g1Done.Visible = False
            .g1Options.Visible = False
            .g1OK.Visible = True
            .g1Cancel.Visible = True
            '.DataGrid1.Item(NewRowDex, 0).focus()
            ''// get a point to click

            'Dim rect As Rectangle = .DataGrid1.GetCellBounds(NewRowDex, 1)
            'Dim lparam As Int32 = ((rect.Left - 4) * 65536) + rect.Top + 4

            ''// click it

            'SendMessage(Handle, WM_LBUTTONDOWN, 0, lparam)
            'SendMessage(Handle, WM_LBUTTONUP, 0, lparam)

            Me.DataGrid1.Select(NewRowDex)
            Me.DataGrid1.Focus()
        End With
    End Sub
    Shared Function SendMessage(ByVal hWnd As IntPtr, ByVal msg As Int32,
        ByVal wParam As Int32, ByVal lParam As Int32) As Boolean
    End Function


    Private Sub g1OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1OK.Click
        With Me
            If "" <> dsTrainObj.Tables("TrainObj").Rows(.DataGrid1.CurrentRowIndex)(0).trim And "" <> dsTrainObj.Tables("TrainObj").Rows(.DataGrid1.CurrentRowIndex)(1).trim Then
                dsTrainObj.Tables("TrainObj").Rows(.DataGrid1.CurrentRowIndex).EndEdit()
                Try
                    daTrainObj.Update(dsTrainObj.Tables("TrainObj"))
                Catch ex As Exception
                    MsgBox("Unable to save changes - " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                End Try

                enabler(False)
                inedit = 1
                .g1Delete.Enabled = permitted("Objectiv", "Delete")
                .g1Delete.Visible = True
                .g1Edit.Visible = True
                .g1Insert.Visible = True
                .g1Done.Visible = False
                .g1Options.Visible = False
                .g1OK.Visible = False
                .g1Cancel.Visible = False
                If past Then
                    If Me.g1Delete.Enabled Then
                        .g1Custom.Visible = True
                    Else
                        .g1Custom.Visible = False
                    End If
                End If
            Else
                Dim usersaid As MsgBoxResult
                usersaid = MsgBox("The Objective number and Title fields must be filled out" + Chr(13) + "in order to insert this record into the database." + Chr(13) + "Click OK to try again." + Chr(13) + "Click Cancel to abandon.", MsgBoxStyle.Exclamation + MsgBoxStyle.OkCancel)
                If usersaid = vbCancel Then
                    g1Cancel_Click(sender, e)
                End If
            End If
        End With
    End Sub

    Private Sub g1Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Cancel.Click
        Me.BindingContext(dsTrainObj.Tables("TrainObj")).CancelCurrentEdit()
        If inedit Then
            dsTrainObj.Tables("TrainObj").Rows(DataGrid1.CurrentRowIndex).CancelEdit()
            dsTrainObj.Tables("TrainObj").Rows(DataGrid1.CurrentRowIndex).RejectChanges()
        Else
            Me.BindingContext(dsTrainObj.Tables("TrainObj")).RemoveAt(DataGrid1.CurrentRowIndex)
        End If
        Dim cm As CurrencyManager = DirectCast(Me.BindingContext(DataGrid1.DataSource, DataGrid1.DataMember), CurrencyManager)
        cm.Refresh()
        Me.DataGrid1.Refresh()
        enabler(False)
        inedit = 0
        Me.g1Delete.Enabled = permitted("Objectiv", "Delete")
        Me.g1Delete.Visible = True
        Me.g1Edit.Visible = True
        Me.g1Insert.Visible = True
        Me.g1Done.Visible = False
        Me.g1Options.Visible = False
        Me.g1OK.Visible = False
        Me.g1Cancel.Visible = False
        If past Then
            If Me.g1Delete.Enabled Then
                Me.g1Custom.Visible = True
            Else
                Me.g1Custom.Visible = False
            End If
        End If

    End Sub
    Private Sub g1Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Edit.Click
        dsTrainObj.Tables("TrainObj").Rows(DataGrid1.CurrentRowIndex).BeginEdit()
        enabler(True)
        Me.DataGrid1.ReadOnly = False
        Me.DataGrid1.AllowNavigation = False
        Me.DataGrid1.Enabled = True
        Me.DataGrid2.Enabled = False
        inedit = 1
        Me.g1Delete.Enabled = permitted("Objectiv", "Delete")
        Me.g1Delete.Visible = False
        Me.g1Edit.Visible = False
        Me.g1Insert.Visible = False
        Me.g1Custom.Visible = False
        Me.g1Done.Visible = False
        Me.g1Options.Visible = False
        Me.g1OK.Visible = True
        Me.g1Cancel.Visible = True
    End Sub
    Private Sub g1Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Delete.Click
        If past Then
            Me.BindingContext(dsTrainObj.Tables("TrainObj")).RemoveAt(DataGrid1.CurrentRowIndex)
        Else
            dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(37) = 0
        End If
        dsTrainObj.Tables("TrainObj").Rows(DataGrid1.CurrentRowIndex).EndEdit()
        daTrainObj.Update(dsTrainObj.Tables("TrainObj"))
    End Sub

    Private Sub g2Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g2Insert.Click
        inSchededit = 0
        Try
            Me.BindingContext(dsSched.Tables("Sched")).EndCurrentEdit()
            Me.BindingContext(dsSched.Tables("Sched")).Position = Me.BindingContext(dsSched.Tables("Sched")).Count - 1
            Me.BindingContext(dsSched.Tables("Sched")).AddNew()
            Me.BindingContext(dsSched.Tables("Sched")).Position = Me.BindingContext(dsSched.Tables("Sched")).Count - 1
            Dim NewRowDex As Integer = Me.BindingContext(dsSched.Tables(0)).Position
            dsSched.Tables(0).Rows(NewRowDex)(0) = dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(0) '* 0  objno,
            dsSched.Tables(0).Rows(NewRowDex)(1) = "" '* 1  progtitle,
            dsSched.Tables(0).Rows(NewRowDex)(2) = "" '* 2  rtrim(staff.last)+', '+rtrim(staff.first)+' '+staff.middle AS resfull,
            dsSched.Tables(0).Rows(NewRowDex)(3) = "" '* 3  schedule.location,
            dsSched.Tables(0).Rows(NewRowDex)(4) = #1/1/1900 12:00:00 PM# '* 4  t_time,
            dsSched.Tables(0).Rows(NewRowDex)(5) = 0 '* 5  durationhr,
            dsSched.Tables(0).Rows(NewRowDex)(6) = 0 '* 6  durationmn,
            dsSched.Tables(0).Rows(NewRowDex)(7) = False '* 7  monday,
            dsSched.Tables(0).Rows(NewRowDex)(8) = False '* 8  tuesday,
            dsSched.Tables(0).Rows(NewRowDex)(9) = False '* 9  wednesday,
            dsSched.Tables(0).Rows(NewRowDex)(10) = False '* 10 thursday,
            dsSched.Tables(0).Rows(NewRowDex)(11) = False '* 11 friday,
            dsSched.Tables(0).Rows(NewRowDex)(12) = False '* 12 saturday,
            dsSched.Tables(0).Rows(NewRowDex)(13) = False '* 13 sunday,
            dsSched.Tables(0).Rows(NewRowDex)(14) = False '* 14 rmonday,
            dsSched.Tables(0).Rows(NewRowDex)(15) = False '* 15 rtuesday,
            dsSched.Tables(0).Rows(NewRowDex)(16) = False '* 16 rwednesday,
            dsSched.Tables(0).Rows(NewRowDex)(17) = False '* 17 rthursday, "
            dsSched.Tables(0).Rows(NewRowDex)(18) = False '* 18 rfriday,
            dsSched.Tables(0).Rows(NewRowDex)(19) = False '* 29 rsaturday,
            dsSched.Tables(0).Rows(NewRowDex)(20) = False '* 20 rsunday,
            dsSched.Tables(0).Rows(NewRowDex)(21) = False '* 21 recorddata,
            dsSched.Tables(0).Rows(NewRowDex)(22) = 0 '* 22 anytime,
            dsSched.Tables(0).Rows(NewRowDex)(23) = "" '* 23 anyper,
            dsSched.Tables(0).Rows(NewRowDex)(24) = 0 '* 24 ranytime,
            dsSched.Tables(0).Rows(NewRowDex)(25) = "" '* 25 ranyper,
            dsSched.Tables(0).Rows(NewRowDex)(26) = #1/1/1900 12:00:00 PM# '* 26 t_time as bogus,
            dsSched.Tables(0).Rows(NewRowDex)(27) = dsTrainObj.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(28) '* 27 resp_key,
            dsSched.Tables(0).Rows(NewRowDex)(28) = dsTrainObj.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(52) '* 28 obj_key,
            dsSched.Tables(0).Rows(NewRowDex)(29) = GetaKey("Schedule") '* 29 sched_key
            Me.DataGrid2.Refresh()
            Me.DataGrid2.CurrentRowIndex = Me.BindingContext(dsSched.Tables("Sched")).Count - 1
            Me.Refresh()
            'dsTrainObj.Tables("Sched").Rows(DataGrid1.CurrentRowIndex)(29) = GetaKey("Schedule")
        Catch ex As Exception

        End Try
        SchedEnabler(True)
        If Not past Then
            'thisform.pageframe1.page4.resp_combo.listindex = thisform.pageframe1.page3.combo2.listindex
            Me.pf1_p4_resp_Combo.SelectedIndex = Me.pf1_p3_Combo2.SelectedIndex
        End If
        'this.parent.refreshthis()
        Me.TabPage1.Enabled = False
        Me.TabPage2.Enabled = False
        Me.TabPage3.Enabled = False
        clash_told = False
        Me.g2Delete.Enabled = False
        Me.g2Delete.Visible = False
        Me.g2Insert.Visible = False
        Me.g2Edit.Visible = False
        Me.g2OK.Visible = True
        Me.g2Cancel.Visible = True
    End Sub

    Private Sub g2OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g2OK.Click
        If "" <> dsSched.Tables("Sched").Rows(Me.DataGrid2.CurrentRowIndex)(0).trim And "" <> dsSched.Tables("Sched").Rows(Me.DataGrid1.CurrentRowIndex)(1).trim Then
            dsSched.Tables("Sched").Rows(DataGrid2.CurrentRowIndex).EndEdit()
            daSched.Update(dsSched.Tables("Sched"))
            Me.g2Delete.Visible = True
            Me.g2Delete.Enabled = permitted("Schedule", "Delete")
            Me.g2Insert.Visible = True
            Me.g2Edit.Visible = True
            Me.g2OK.Visible = False
            Me.g2Cancel.Visible = False
            SchedEnabler(False)
            inSchededit = 1
            Me.TabPage1.Enabled = True
            Me.TabPage2.Enabled = True
            Me.TabPage3.Enabled = True
            'if ""<>trim(thisform.pageframe1.page4.progtitle_Text.value) 
            'and  ( 
            '        (         (this.parent.parent.mon_checkbox1.value=true) 
            '         .or.     (this.parent.parent.tues_checkbox2.value=true) 
            '         .or.     (this.parent.parent.wed_checkbox3.value=true) 
            '         .or.     (this.parent.parent.thur_checkbox4.value=true) 
            '         .or.     (this.parent.parent.fri_checkbox5.value=true) 
            '         .or.     (this.parent.parent.sat_checkbox6.value=true) 
            '         .or.     (this.parent.parent.sun_checkbox7.value=true)
            '        ) 
            '      .or.   (""<>trim(str(this.parent.parent.do_Text.value)) 
            '                and  ""<>trim(this.parent.parent.do_Combo.value)
            '             )
            '     )
            If "" <> Me.pf1_p4_progtitle_Text.Text.Trim _
            And ((Me.pf1_p4_mon_CheckBox1.CheckState = CheckState.Checked _
                  Or Me.pf1_p4_tues_CheckBox2.CheckState = CheckState.Checked _
                  Or Me.pf1_p4_wed_CheckBox3.CheckState = CheckState.Checked _
                  Or Me.pf1_p4_thur_checkbox4.CheckState = CheckState.Checked _
                  Or Me.pf1_p4_fri_CheckBox5.CheckState = CheckState.Checked _
                  Or Me.pf1_p4_sat_CheckBox6.CheckState = CheckState.Checked _
                  Or Me.pf1_p4_sun_CheckBox7.CheckState = CheckState.Checked) _
            Or ("" <> Me.pf1_p4_do_Text.Text.Trim And "" <> Me.pf1_p4_do_Combo.Text.Trim)) Then
                'if .dataray[max(.list.listindex,1),2]<>.beforeimage[max(.list.listindex,1),2]
                '   if dssched.Tables("Sched").Rows(me.DataGrid2.CurrentRowIndex)(1)<>.beforeimage[max(.list.listindex,1),2]
                '    For j = 1 To thisform.gsel1.rowcount
                '        if trim(str(thisform.gsel1.dataray[thisform.gsel1.list.listindex,tobj_gs1_pkey]))==trim(str(.dataray[j,29]))
                '            usersaid = timedmessage("The Objective Title has changed." + Chr(13) + "Would you like to change the title of the objective associated with this schedule item as well?", 36)
                '            If usersaid = 6 Then
                '                thisform.gsel1.dataray[j,2]=.dataray[.list.listindex,2]
                '                thisform.deferredupdatecount = thisform.deferredupdatecount + 1
                '                dimension thisform.deferredupdates[thisform.deferredupdatecount]
                '                thisform.deferredupdates[thisform.deferredupdatecount]="update objectiv set progtitle ='"+trim(.dataray[.list.listindex,2])+"' where obj_key ='"+trim(str(.dataray[.list.listindex,29]))+"'"
                '            End If
                '            thisform.gsel1.list.refresh()
                '        End If
                '    Next
                'End If
                '   if .dataray[.list.listindex,28]<>.beforeimage[.list.listindex,28]
                '       wc=servobjchangegrants(thisform, openclikey, .dataray[.list.listindex,30], .beforeimage[.list.listindex,28], .dataray[.list.listindex,28])
                'End If
            Else
                Dim usersaid As MsgBoxResult
                usersaid = MsgBox("In order to insert this record into the database at least one of the following requirements must be met." + Chr(13) + "1. The purpose field must be filled out and at least one day of the week in the first row of days " + Chr(13) + "2. A number must be entered in the box next to the word 'Do' and a choice made from the combo box next to 'x per'" + Chr(13) + "" + Chr(13) + "Click OK to try again." + Chr(13) + "Click Cancel to abandon insert.", MsgBoxStyle.Exclamation + MsgBoxStyle.OkCancel)
                If usersaid = vbCancel Then
                    g2Cancel_Click(sender, e)
                    'If this.parent.rowcount = 0 Then
                    '    this.parent.parent.resp_Combo.displayvalue = ""
                    'End If
                End If
            End If
            clash_told = True
            'if set("MESSAGE",1)="Conflict Resolved"
            '    set Message to
            'End If

        Else
            Dim usersaid As MsgBoxResult
            usersaid = MsgBox("The Objective number and Title fields must be filled out" + Chr(13) + "in order to insert this record into the database." + Chr(13) + "Click OK to try again." + Chr(13) + "Click Cancel to abandon.", MsgBoxStyle.Exclamation + MsgBoxStyle.OkCancel)
            If usersaid = vbCancel Then
                g2Cancel_Click(sender, e)
            End If
        End If
    End Sub
    Private Sub g2Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g2Delete.Click
        'If past Then
        Me.BindingContext(dsSched.Tables("Sched")).RemoveAt(DataGrid2.CurrentRowIndex)
        'Else
        '    dsSched.Tables("Sched").Rows(Me.DataGrid1.CurrentRowIndex)(37) = 0
        'End If
        dsTrainObj.Tables("TrainObj").Rows(DataGrid1.CurrentRowIndex).EndEdit()
        daTrainObj.Update(dsTrainObj.Tables("TrainObj"))
    End Sub
    Private Sub g2Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g2Edit.Click
        dsSched.Tables("Sched").Rows(DataGrid2.CurrentRowIndex).BeginEdit()
        SchedEnabler(True)
        Me.DataGrid1.Enabled = False
        inSchededit = 1
        Me.TabPage1.Enabled = True
        Me.TabPage2.Enabled = True
        Me.TabPage3.Enabled = True
        Me.g2Delete.Enabled = False
        Me.g2Delete.Visible = False
        Me.g2Insert.Visible = False
        Me.g2Edit.Visible = False
        Me.g2OK.Visible = True
        Me.g2Cancel.Visible = True
    End Sub

    Private Sub g2Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g2Cancel.Click
        Me.BindingContext(dsSched.Tables("Sched")).CancelCurrentEdit()
        dsSched.Tables("Sched").Rows(DataGrid2.CurrentRowIndex).RejectChanges()
        If inSchededit Then
            dsSched.Tables("Sched").Rows(DataGrid2.CurrentRowIndex).CancelEdit()
        Else
            Me.BindingContext(dsSched.Tables("Sched")).RemoveAt(DataGrid2.CurrentRowIndex)
        End If
        Dim cm As CurrencyManager = DirectCast(Me.BindingContext(DataGrid2.DataSource, DataGrid2.DataMember), CurrencyManager)
        cm.Refresh()
        Me.DataGrid2.Refresh()
        SchedEnabler(False)
        inSchededit = 0
        Me.TabPage1.Enabled = False
        Me.TabPage2.Enabled = False
        Me.TabPage3.Enabled = False
        clash_told = True
        'if set("MESSAGE",1)="Conflict Resolved"
        '    set Message to
        'End If
        Me.g2Delete.Enabled = permitted("Schedule", "Delete")
        Me.g2Delete.Visible = True
        Me.g2Insert.Visible = True
        Me.g2Edit.Visible = True
        Me.g2OK.Visible = False
        Me.g2Cancel.Visible = False

    End Sub
    'Private Sub TabControl1_SelectedIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles TabControl1.SelectedIndexChanged

    'If TabControl1.SelectedTab.Name.Trim Is "TabPage4" Then
    '    'LoadSchedule()
    '    If SchedTransCommitted Then
    '        GetScheduleConnection()
    '        SchedTrans = SchedConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
    '        SchedCmd.Transaction = SchedTrans
    '        SchedTransCommitted = False
    '    End If
    '    Dim tq As String
    '    tq = "select location, longtitle, htb, fieldd, item from piklist where fieldd='SCHEDULE.LOCATION' order by item"
    '    Try
    '        SchedCmd.CommandText = tq
    '        daSched.SelectCommand = SchedCmd
    '        Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daSched)
    '        daSched.Fill(dsSched, "Sched")
    '        daSched.InsertCommand = cb.GetInsertCommand()
    '        daSched.UpdateCommand = cb.GetUpdateCommand()
    '        daSched.DeleteCommand = cb.GetDeleteCommand()
    '    Catch ex As Exception
    '        MsgBox("Error: Unable to access Schedule table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OKOnly, "Select Schedule")
    '    End Try
    '    If dsSched.Tables("Sched").Rows.Count > 0 Then
    '        ReDim schedloc(dsSched.Tables("Sched").Rows.Count - 1)
    '        Dim z As Integer
    '        Dim SchedRow As DataRow
    '        z = 0
    '        For Each SchedRow In dsSched.Tables("Sched").Rows
    '            SchedRow(z) = SchedRow("item").trim
    '            z = z + 1
    '        Next
    '    End If
    '    'Me.DataGrid2.DataBindings.Clear()
    'End If
    'End Sub

    'Private Sub pf1_p3_Spinner1_ValueChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles pf1_p3_Spinner1.ValueChanged
    '    cyclerefresh()
    '    cycleme()
    'End Sub

    'Private Sub pf1_p3_Combo1_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles pf1_p3_Combo1.SelectedIndexChanged
    '    cyclerefresh()
    '    cycleme()
    'End Sub

    Private Sub pf1_p3_Check1_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles pf1_p3_Check1.CheckedChanged
        If Not inload Then
            'If this.Value = False And Trim(thisform.pageframe1.page3.combo3.Value) = "Approved" Then
            If Me.pf1_p3_Check1.CheckState = CheckState.Unchecked And Me.pf1_p3_Combo3.Text.Trim = "Approved" Then
                MsgBox("Cannot set priority off when status is Approved", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                pf1_p3_Check1.CheckState = CheckState.Checked
            Else
                'if pf1_p3_Check1.Checked and not trim(thisform.pageframe1.page3.combo3.Value)="Approved" and not ""==trim(thisform.pageframe1.page3.combo3.Value)
                If pf1_p3_Check1.CheckState = CheckState.Checked And Not Me.pf1_p3_Combo3.Text.Trim = "Approved" _
                And Not "" = Me.pf1_p3_Combo3.Text.Trim Then
                    MsgBox("Cannot set priority on when status is " & Me.pf1_p3_Combo3.Text.Trim, MsgBoxStyle.Information + MsgBoxStyle.OkOnly)
                    pf1_p3_Check1.CheckState = CheckState.Unchecked
                End If
            End If
        End If
    End Sub

    Private Sub pf1_p3_Text5_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles pf1_p3_Text5.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub pf1_p3_Text5_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs) Handles pf1_p3_Text5.Validating
        Dim retval As Boolean
        If Not inload Then
            If dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(13) = 1 Then 'thisform.gsel1.dataray[thisform.gsel1.list.listindex,14]=1
                If Val(Me.pf1_p3_Text5.ToString.Trim) > 100 Or Me.pf1_p3_Check3.CheckState = CheckState.Checked _
                And Val(Me.pf1_p3_Text5.ToString.Trim) <= Val(Me.pf1_p3_Text4.ToString.Trim) _
                Or Val(Me.pf1_p3_Text5.ToString.Trim) < 1 Then
                    MsgBox("Target step may not exceed 100% or be less than the baseline and must be greater than 0.    Unchecking target check box.", MsgBoxStyle.Information + MsgBoxStyle.OkOnly)
                    Me.pf1_p3_Check2.CheckState = CheckState.Unchecked 'thisform.pageframe1.page3.check2.value=false
                    'Me.pf1_p3_Check2.Refresh() 'thisform.pageframe1.page3.check2.refresh()
                    retval = True
                Else
                    retval = True
                End If
            Else
                If dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(8) = 1 Then 'thisform.gsel1.dataray[thisform.gsel1.list.listindex,9]=1
                    'If (thisform.pageframe1.page3.check3.value And Val(LTrim(Str(this.value))) <= Val(LTrim(Str(thisform.pageframe1.page3.text4.value)))) 
                    'Or Val(LTrim(Str(this.value))) < 0 Then
                    If (Me.pf1_p3_Check3.CheckState = CheckState.Checked And Val(Me.pf1_p3_Text5.ToString.Trim) <= Val(Me.pf1_p3_Text4.ToString.Trim)) _
                    Or Val(Me.pf1_p3_Text5.ToString.Trim) < 0 Then
                        MsgBox("Target step may not be less than the baseline and must be greater than 0.  Unchecking target check box.", MsgBoxStyle.Information + MsgBoxStyle.OkOnly)
                        Me.pf1_p3_Check2.CheckState = CheckState.Unchecked 'thisform.pageframe1.page3.check2.value=false
                        'Me.pf1_p3_Check2.Refresh() 'thisform.pageframe1.page3.check2.refresh()
                        retval = True
                    Else
                        retval = True
                    End If
                Else
                    'if val(ltrim(str(this.value))) > val(ltrim(str(thisform.gsel1.dataray[thisform.gsel1.list.listindex,32]))) or (thisform.pageframe1.page3.check3.value and val(ltrim(str(this.value)))<=val(ltrim(str(thisform.pageframe1.page3.text4.value)))) or val(ltrim(str(this.value)))<1
                    If Val(Me.pf1_p3_Text5.ToString.Trim) > Val(dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(31).ToString.Trim) _
                    Or (Me.pf1_p3_Check3.CheckState = CheckState.Checked And Val(Me.pf1_p3_Text5.ToString.Trim) <= Val(Me.pf1_p3_Text4.ToString.Trim)) _
                    Or Val(Me.pf1_p3_Text5.ToString.Trim) < 1 Then
                        MsgBox("Target step may not exceed total number of steps or be less than the baseline and must be greater than 0.  Unchecking target check box.", MsgBoxStyle.Information + MsgBoxStyle.OkOnly)
                        Me.pf1_p3_Check2.CheckState = CheckState.Unchecked 'thisform.pageframe1.page3.check2.value=false
                        'Me.pf1_p3_Check2.Refresh() 'thisform.pageframe1.page3.check2.refresh()
                        retval = True
                    Else
                        retval = True
                    End If
                End If
            End If
            If Not retval Then
                Me.pf1_p3_Text5.Invalidate() 'Return retval
            End If
        End If
    End Sub

    Private Sub pf1_p3_Combo2_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles pf1_p3_Combo2.SelectedIndexChanged
        'holdlock = thisform.lockscreen
        'thisform.lockscreen=true
        With Me
            If inedit Then
                If Not which1key = 0 Then
                    Dim transfer As MsgBoxResult
                    transfer = MsgBox("Transfer responsibilities to another staff member?", MsgBoxStyle.Question + MsgBoxStyle.YesNo)
                    If transfer = vbYes Then
                        Dim z, newstaffkey As Integer
                        For z = 0 To allStaff.GetUpperBound(0)
                            If Me.pf1_p3_Combo2.Text.Trim = allStaff(z).StaffName.Trim Then
                                newstaffkey = allStaff(z).StaffKey
                                Exit For
                            End If
                        Next
                        Dim xFerRespForm As New TransferResp2
                        xFerRespForm.ShowDialog()
                        xFerRespForm.Dispose()
                        xFerRespForm = Nothing
                        'If Really Then
                        GetTabConn()
                        XferStuffCmd = TabConnection.CreateCommand
                        Dim tq As String
                        If just Then
                            tq = "select resp_key from objectiv where objectiv.resp_key=" & dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(28).ToString.Trim + " and objectiv.client_key=" + openclikey.ToString.Trim
                            Try
                                XferStuffCmd.CommandText = tq
                                daXferStuff.SelectCommand = XferStuffCmd
                                daXferStuff.Fill(dsXferStuff, "objectiv")
                            Catch ex As Exception
                                MsgBox("Error:  Unable to select from Objectiv where resp_key = " & dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(28).ToString.Trim & " and objectiv.client_key=" & openclikey.ToString.Trim & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly, "Select Objectiv")
                            End Try

                            tq = "select resp_key from schedule where schedule.resp_key=" + dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(28).ToString.Trim + " and schedule.client_key=" + openclikey.ToString.Trim
                            Try
                                XferStuffCmd.CommandText = tq
                                daXferStuff.SelectCommand = XferStuffCmd
                                daXferStuff.Fill(dsXferStuff, "schedule")
                            Catch ex As Exception
                                MsgBox("Error:  Unable to select from Schedule where resp_key = " & dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(28).ToString.Trim & " and objectiv.client_key=" & openclikey.ToString.Trim & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly, "Select Schedule")
                            End Try
                            If dsXferStuff.Tables("objectiv").Rows.Count > 0 Then
                                If DeferredUpdateCount >= 0 Then
                                    z = DeferredUpdateRay.GetUpperBound(0) + 1
                                    ReDim Preserve DeferredUpdateRay(z)
                                Else
                                    ReDim DeferredUpdateRay(0)
                                    z = 0
                                End If
                                DeferredUpdateRay(z) = "update objectiv set objectiv.resp_key='" + newstaffkey.ToString.Trim + "' where objectiv.resp_key=" + which1key.ToString.Trim + " and objectiv.obj_key=" + dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(52).ToString.Trim
                                DeferredUpdateCount = DeferredUpdateCount + 1
                            End If
                            If dsXferStuff.Tables("schedule").Rows.Count > 0 Then 'not oSchedule.eof Then
                                If DeferredUpdateCount >= 0 Then
                                    z = DeferredUpdateRay.GetUpperBound(0) + 1
                                    ReDim Preserve DeferredUpdateRay(z)
                                Else
                                    ReDim DeferredUpdateRay(0)
                                    z = 0
                                End If
                                Dim XferRow As DataRow
                                For Each XferRow In dsXferStuff.Tables("schedule").Rows
                                    DeferredUpdateRay(z) = "update schedule set schedule.resp_key='" + newstaffkey.ToString.Trim + "' where schedule.resp_key=" + which1key.ToString.Trim + " and schedule.obj_key=" + dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(52).ToString.Trim
                                    DeferredUpdateCount = DeferredUpdateCount + 1
                                Next
                            End If
                        ElseIf justthis Then
                            tq = "select resp_key from servobj where servobj.resp_key=" + dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(28).ToString.Trim + " and servobj.client_key=" + openclikey.ToString.Trim
                            Try
                                XferStuffCmd.CommandText = tq
                                daXferStuff.SelectCommand = XferStuffCmd
                                daXferStuff.Fill(dsXferStuff, "servobj")
                            Catch ex As Exception
                                MsgBox("Error:  Unable to select from Servobj where resp_key = " & dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(28).ToString.Trim & " and objectiv.client_key=" & openclikey.ToString.Trim & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly, "Select Servobj")
                            End Try

                            tq = "select resp_key from objectiv where objectiv.resp_key=" + dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(28).ToString.Trim + " and objectiv.client_key=" + openclikey.ToString.Trim
                            Try
                                XferStuffCmd.CommandText = tq
                                daXferStuff.SelectCommand = XferStuffCmd
                                daXferStuff.Fill(dsXferStuff, "objectiv")
                            Catch ex As Exception
                                MsgBox("Error:  Unable to select from Objectiv where resp_key = " & dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(28).ToString.Trim & " and objectiv.client_key=" & openclikey.ToString.Trim & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly, "Select Objectiv")
                            End Try

                            tq = "select resp_key from schedule where schedule.resp_key=" + dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(28).ToString.Trim + " and schedule.client_key=" + openclikey.ToString.Trim
                            Try
                                XferStuffCmd.CommandText = tq
                                daXferStuff.SelectCommand = XferStuffCmd
                                daXferStuff.Fill(dsXferStuff, "schedule")
                            Catch ex As Exception
                                MsgBox("Error:  Unable to select from Schedule where resp_key = " & dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(28).ToString.Trim & " and objectiv.client_key=" & openclikey.ToString.Trim & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly, "Select Schedule")
                            End Try

                            tq = "select resp_key from clients where clients.resp_key=" + dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(28).ToString.Trim + " and clients.client_key=" + openclikey.ToString.Trim
                            Try
                                XferStuffCmd.CommandText = tq
                                daXferStuff.SelectCommand = XferStuffCmd
                                daXferStuff.Fill(dsXferStuff, "clients")
                            Catch ex As Exception
                                MsgBox("Error:  Unable to select from Clients where resp_key = " & dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(28).ToString.Trim & " and objectiv.client_key=" & openclikey.ToString.Trim & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly, "Select Clients")
                            End Try

                            tq = "select bhvrsp_key from clients where clients.bhvrsp_key=" + dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(28).ToString.Trim + " and clients.client_key=" + openclikey.ToString.Trim
                            Try
                                XferStuffCmd.CommandText = tq
                                daXferStuff.SelectCommand = XferStuffCmd
                                daXferStuff.Fill(dsXferStuff, "clientsBHV")
                            Catch ex As Exception
                                MsgBox("Error:  Unable to select from Clients where bhvresp_key = " & dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(28).ToString.Trim & " and objectiv.client_key=" & openclikey.ToString.Trim & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly, "Select Clients")
                            End Try


                            tq = "select staff_key from teammemb where teammemb.staff_key=" + dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(28).ToString.Trim + " and teammemb.client_key=" + openclikey.ToString.Trim
                            Try
                                XferStuffCmd.CommandText = tq
                                daXferStuff.SelectCommand = XferStuffCmd
                                daXferStuff.Fill(dsXferStuff, "teammemb")
                            Catch ex As Exception
                                MsgBox("Error:  Unable to select from Teammemb where resp_key = " & dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(28).ToString.Trim & " and objectiv.client_key=" & openclikey.ToString.Trim & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly, "Select Teammemb")
                            End Try


                            If dsXferStuff.Tables("servobj").Rows.Count > 0 Then 'not oServobj.eof Then
                                If DeferredUpdateCount >= 0 Then
                                    z = DeferredUpdateRay.GetUpperBound(0) + 1
                                    ReDim Preserve DeferredUpdateRay(z)
                                Else
                                    ReDim DeferredUpdateRay(0)
                                    z = 0
                                End If
                                DeferredUpdateRay(z) = "update servobj set servobj.resp_key='" + newstaffkey.ToString.Trim + "' where servobj.resp_key=" + which1key.ToString.Trim + " and servobj.client_key=" + openclikey.ToString.Trim
                                DeferredUpdateCount = DeferredUpdateCount + 1
                            End If

                            If dsXferStuff.Tables("objectiv").Rows.Count > 0 Then 'not oTrainobj.eof Then
                                If DeferredUpdateCount >= 0 Then
                                    z = DeferredUpdateRay.GetUpperBound(0) + 1
                                    ReDim Preserve DeferredUpdateRay(z)
                                Else
                                    ReDim DeferredUpdateRay(0)
                                    z = 0
                                End If
                                DeferredUpdateRay(z) = "update objectiv set objectiv.resp_key='" + newstaffkey.ToString.Trim + "' where objectiv.resp_key=" + which1key.ToString.Trim + " and objectiv.client_key=" + openclikey.ToString.Trim
                                DeferredUpdateCount = DeferredUpdateCount + 1
                            End If

                            If dsXferStuff.Tables("schedule").Rows.Count > 0 Then 'not oSchedule.eof Then
                                If DeferredUpdateCount >= 0 Then
                                    z = DeferredUpdateRay.GetUpperBound(0) + 1
                                    ReDim Preserve DeferredUpdateRay(z)
                                Else
                                    ReDim DeferredUpdateRay(0)
                                    z = 0
                                End If
                                DeferredUpdateRay(z) = "update schedule set schedule.resp_key='" + newstaffkey.ToString.Trim + "' where schedule.resp_key=" + which1key.ToString.Trim + " and schedule.client_key=" + openclikey.ToString.Trim
                                DeferredUpdateCount = DeferredUpdateCount + 1
                            End If

                            If dsXferStuff.Tables("clients").Rows.Count > 0 Then 'not oClients.eof Then
                                If DeferredUpdateCount >= 0 Then
                                    z = DeferredUpdateRay.GetUpperBound(0) + 1
                                    ReDim Preserve DeferredUpdateRay(z)
                                Else
                                    ReDim DeferredUpdateRay(0)
                                    z = 0
                                End If
                                DeferredUpdateRay(z) = "update clients set clients.resp_key='" + newstaffkey.ToString.Trim + "' where clients.resp_key=" + which1key.ToString.Trim + " and clients.client_key=" + openclikey.ToString.Trim
                                DeferredUpdateCount = DeferredUpdateCount + 1
                            End If

                            If dsXferStuff.Tables("clientsBHV").Rows.Count > 0 Then 'not oClientsBehav.eof Then
                                If DeferredUpdateCount >= 0 Then
                                    z = DeferredUpdateRay.GetUpperBound(0) + 1
                                    ReDim Preserve DeferredUpdateRay(z)
                                Else
                                    ReDim DeferredUpdateRay(0)
                                    z = 0
                                End If
                                DeferredUpdateRay(z) = "update clients set clients.bhvrsp_key='" + newstaffkey.ToString.Trim + "' where clients.bhvrsp_key=" + which1key.ToString.Trim + " and clients.client_key=" + openclikey.ToString.Trim
                                DeferredUpdateCount = DeferredUpdateCount + 1
                            End If

                            If dsXferStuff.Tables("teammemb").Rows.Count > 0 Then 'not oTeammemb.eof Then
                                If DeferredUpdateCount >= 0 Then
                                    z = DeferredUpdateRay.GetUpperBound(0) + 1
                                    ReDim Preserve DeferredUpdateRay(z)
                                Else
                                    ReDim DeferredUpdateRay(0)
                                    z = 0
                                End If
                                DeferredUpdateRay(z) = "update teammemb set teammemb.staff_key='" + newstaffkey.ToString.Trim + "' where teammemb.staff_key=" + which1key.ToString.Trim + " and teammemb.client_key=" + openclikey.ToString.Trim
                                DeferredUpdateCount = DeferredUpdateCount + 1
                            End If
                        ElseIf entire Then
                            tq = "select resp_key from servobj where servobj.resp_key=" + dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(28).ToString.Trim
                            Try
                                XferStuffCmd.CommandText = tq
                                daXferStuff.SelectCommand = XferStuffCmd
                                daXferStuff.Fill(dsXferStuff, "servobj")
                            Catch ex As Exception
                                MsgBox("Error:  Unable to select from Servobj where resp_key = " & dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(28).ToString.Trim & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly, "Select Servobj")
                            End Try

                            tq = "select resp_key from objectiv where objectiv.resp_key=" + dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(28).ToString.Trim
                            Try
                                XferStuffCmd.CommandText = tq
                                daXferStuff.SelectCommand = XferStuffCmd
                                daXferStuff.Fill(dsXferStuff, "objectiv")
                            Catch ex As Exception
                                MsgBox("Error:  Unable to select from Objectiv where resp_key = " & dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(28).ToString.Trim & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly, "Select Objectiv")
                            End Try

                            tq = "select resp_key from schedule where schedule.resp_key=" + dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(28).ToString.Trim
                            Try
                                XferStuffCmd.CommandText = tq
                                daXferStuff.SelectCommand = XferStuffCmd
                                daXferStuff.Fill(dsXferStuff, "schedule")
                            Catch ex As Exception
                                MsgBox("Error:  Unable to select from Schedule where resp_key = " & dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(28).ToString.Trim & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly, "Select Schedule")
                            End Try

                            tq = "select resp_key from clients where clients.resp_key=" + dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(28).ToString.Trim
                            Try
                                XferStuffCmd.CommandText = tq
                                daXferStuff.SelectCommand = XferStuffCmd
                                daXferStuff.Fill(dsXferStuff, "clients")
                            Catch ex As Exception
                                MsgBox("Error:  Unable to select from Clients where resp_key = " & dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(28).ToString.Trim & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly, "Select Clients")
                            End Try

                            tq = "select bhvrsp_key from clients where clients.bhvrsp_key=" + dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(28).ToString.Trim
                            Try
                                XferStuffCmd.CommandText = tq
                                daXferStuff.SelectCommand = XferStuffCmd
                                daXferStuff.Fill(dsXferStuff, "clientsBHV")
                            Catch ex As Exception
                                MsgBox("Error:  Unable to select from Clients where bhvresp_key = " & dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(28).ToString.Trim & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly, "Select Clients")
                            End Try

                            tq = "select resp_key from mpfelements where mpfelements.resp_key=" + dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(28).ToString.Trim
                            Try
                                XferStuffCmd.CommandText = tq
                                daXferStuff.SelectCommand = XferStuffCmd
                                daXferStuff.Fill(dsXferStuff, "mpfelements")
                            Catch ex As Exception
                                MsgBox("Error:  Unable to select from Mpfelements where resp_key = " & dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(28).ToString.Trim & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly, "Select Mpfelements")
                            End Try

                            tq = "select staff_key from teammemb where teammemb.staff_key=" + dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(28).ToString.Trim
                            Try
                                XferStuffCmd.CommandText = tq
                                daXferStuff.SelectCommand = XferStuffCmd
                                daXferStuff.Fill(dsXferStuff, "teammemb")
                            Catch ex As Exception
                                MsgBox("Error:  Unable to select from Teammemb where resp_key = " & dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(28).ToString.Trim & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly, "Select Teammemb")
                            End Try

                            'If dsXferStuff.Tables("schedule").Rows.Count > 0 Then 'not oSchedule.eof Then
                            '    Dim z As Integer
                            '    If DeferredUpdateCount >= 0 Then
                            '        ReDim Preserve DeferredUpdateRay(DeferredUpdateRay.GetUpperBound(0) + dsXferStuff.Tables("schedule").Rows.Count)
                            '        z = DeferredUpdateRay.GetUpperBound(0) + 1
                            '    Else
                            '        ReDim DeferredUpdateRay(dsXferStuff.Tables("schedule").Rows.Count - 1)
                            '        z = 0
                            '    End If
                            '    Dim XferRow As DataRow
                            '    For Each XferRow In dsXferStuff.Tables("schedule").Rows
                            '        DeferredUpdateRay(z) = "update schedule set schedule.resp_key='" + newstaffkey.ToString.Trim + "' where schedule.resp_key=" + which1key.tostring.trim + " and schedule.obj_key=" + dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(52).ToString.Trim
                            '        DeferredUpdateCount = DeferredUpdateCount + 1
                            '    Next
                            'End If

                            If dsXferStuff.Tables("servobj").Rows.Count > 0 Then 'not oServobj.eof Then
                                If DeferredUpdateCount >= 0 Then
                                    z = DeferredUpdateRay.GetUpperBound(0) + 1
                                    ReDim Preserve DeferredUpdateRay(z)
                                Else
                                    ReDim DeferredUpdateRay(0)
                                    z = 0
                                End If
                                DeferredUpdateRay(z) = "update servobj set servobj.resp_key='" + newstaffkey.ToString.Trim + "' where servobj.resp_key=" + dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(28).ToString.Trim
                                DeferredUpdateCount = DeferredUpdateCount + 1
                            End If

                            If dsXferStuff.Tables("objectiv").Rows.Count > 0 Then 'not oTrainobj.eof Then
                                If DeferredUpdateCount >= 0 Then
                                    z = DeferredUpdateRay.GetUpperBound(0) + 1
                                    ReDim Preserve DeferredUpdateRay(z)
                                Else
                                    ReDim DeferredUpdateRay(0)
                                    z = 0
                                End If
                                DeferredUpdateRay(z) = "update objectiv set objectiv.resp_key='" + newstaffkey.ToString.Trim + "' where objectiv.resp_key=" + dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(28).ToString.Trim
                                DeferredUpdateCount = DeferredUpdateCount + 1
                            End If

                            If dsXferStuff.Tables("schedule").Rows.Count > 0 Then 'not oSchedule.eof Then
                                If DeferredUpdateCount >= 0 Then
                                    z = DeferredUpdateRay.GetUpperBound(0) + 1
                                    ReDim Preserve DeferredUpdateRay(z)
                                Else
                                    ReDim DeferredUpdateRay(0)
                                    z = 0
                                End If
                                DeferredUpdateRay(z) = "update schedule set schedule.resp_key='" + newstaffkey.ToString.Trim + "' where schedule.resp_key=" + dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(28).ToString.Trim
                                DeferredUpdateCount = DeferredUpdateCount + 1
                            End If

                            If dsXferStuff.Tables("clients").Rows.Count > 0 Then 'not oClients.eof Then
                                If DeferredUpdateCount >= 0 Then
                                    z = DeferredUpdateRay.GetUpperBound(0) + 1
                                    ReDim Preserve DeferredUpdateRay(z)
                                Else
                                    ReDim DeferredUpdateRay(0)
                                    z = 0
                                End If
                                DeferredUpdateRay(z) = "update clients set clients.resp_key='" + newstaffkey.ToString.Trim + "' where clients.resp_key=" + dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(28).ToString.Trim
                                DeferredUpdateCount = DeferredUpdateCount + 1
                            End If

                            If dsXferStuff.Tables("clientsBHV").Rows.Count > 0 Then 'not oClientsBehav.eof Then
                                If DeferredUpdateCount >= 0 Then
                                    z = DeferredUpdateRay.GetUpperBound(0) + 1
                                    ReDim Preserve DeferredUpdateRay(z)
                                Else
                                    ReDim DeferredUpdateRay(0)
                                    z = 0
                                End If
                                DeferredUpdateRay(z) = "update clients set clients.bhvrsp_key='" + newstaffkey.ToString.Trim + "' where clients.bhvrsp_key=" + dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(28).ToString.Trim
                                DeferredUpdateCount = DeferredUpdateCount + 1
                            End If

                            If dsXferStuff.Tables("mpfelements").Rows.Count > 0 Then 'not oMpfelements.eof Then
                                If DeferredUpdateCount >= 0 Then
                                    z = DeferredUpdateRay.GetUpperBound(0) + 1
                                    ReDim Preserve DeferredUpdateRay(z)
                                Else
                                    ReDim DeferredUpdateRay(0)
                                    z = 0
                                End If
                                DeferredUpdateRay(z) = "update mpfelements set mpfelements.resp_key='" + newstaffkey.ToString.Trim + "' where mpfelements.resp_key=" + dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(28).ToString.Trim
                                DeferredUpdateCount = DeferredUpdateCount + 1
                            End If

                            If dsXferStuff.Tables("teammemb").Rows.Count > 0 Then 'not oTeammemb.eof Then
                                If DeferredUpdateCount >= 0 Then
                                    z = DeferredUpdateRay.GetUpperBound(0) + 1
                                    ReDim Preserve DeferredUpdateRay(z)
                                Else
                                    ReDim DeferredUpdateRay(0)
                                    z = 0
                                End If
                                DeferredUpdateRay(z) = "update teammemb set teammemb.staff_key='" + newstaffkey.ToString.Trim + "' where teammemb.staff_key=" + dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(28).ToString.Trim
                                DeferredUpdateCount = DeferredUpdateCount + 1
                            End If
                        End If
                        dsXferStuff.Clear()
                        dsXferStuff.Dispose()
                        dsXferStuff = Nothing
                        daXferStuff.Dispose()
                        daXferStuff = Nothing
                        dropconn(TabConnection)
                        'which1key=ltrim(str(allstaff[this.listindex,2]))
                        'thisform.gsel1.bok.click()
                        dsTrainObj.Tables("TrainObj").Rows(DataGrid1.CurrentRowIndex).EndEdit()
                        daTrainObj.Update(dsTrainObj.Tables("TrainObj"))
                        'thisform.formapply.click()
                        FormApply_Click()
                        'thisform.gsel1.dataload()
                        'thisform.pageframe1.page4.gsel7.dataload()
                        LoadSchedule()
                        'thisform.refreshme()
                    End If
                Else
                    Dim allstafrow As Integer
                    For allstafrow = 0 To allStaff.GetUpperBound(0)
                        If allStaff(allstafrow).StaffName.ToString.Trim = Me.pf1_p3_Combo2.Text.Trim Then
                            dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(28) = allStaff(allstafrow).StaffKey 'thisform.gsel1.dataray[thisform.gsel1.list.listindex,29]=allstafkey
                            Exit For
                        End If
                    Next
                End If
                'thisform.lockscreen = holdlock
            End If
        End With

    End Sub

    Private Sub pf1_p3_Combo2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles pf1_p3_Combo2.GotFocus
        which1key = dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(28) 'thisform.gsel1.dataray[thisform.gsel1.list.listindex,29]
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub pf1_p3_Combo3_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles pf1_p3_Combo3.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub pf1_p3_Combo3_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles pf1_p3_Combo3.SelectedIndexChanged
        If Me.pf1_p3_Combo3.SelectedIndex = 1 Then 'this.ListIndex = 2 Then
            dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(22) = True 'thisform.gsel1.dataray[thisform.gsel1.list.ListIndex,23]=true
        Else
            dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(22) = False 'thisform.gsel1.dataray[thisform.gsel1.list.ListIndex,23]=false
        End If

        'thisform.pageframe1.page3.check1.Refresh()

    End Sub
    Private Sub SchedEnabler(ByRef param As Boolean)
        With Me
            .pf1_p4_objno_Combo.Enabled = param
            .pf1_p4_progtitle_Text.Enabled = param
            .pf1_p4_resp_Combo.Enabled = param
            .pf1_p4_location_Combo.Enabled = param
            .pf1_p4_time_Text.Enabled = param
            .pf1_p4_Spinner1.Enabled = param
            .pf1_p4_Spinner2.Enabled = param
            .pf1_p4_mon_CheckBox1.Enabled = param
            .pf1_p4_tues_CheckBox2.Enabled = param
            .pf1_p4_wed_CheckBox3.Enabled = param
            .pf1_p4_thur_checkbox4.Enabled = param
            .pf1_p4_fri_CheckBox5.Enabled = param
            .pf1_p4_sat_CheckBox6.Enabled = param
            .pf1_p4_sun_CheckBox7.Enabled = param
            .pf1_p4_rmon_CheckBox8.Enabled = param
            .pf1_p4_rtues_CheckBox9.Enabled = param
            .pf1_p4_rwed_CheckBox10.Enabled = param
            .pf1_p4_rthur_CheckBox11.Enabled = param
            .pf1_p4_rfri_CheckBox12.Enabled = param
            .pf1_p4_rsat_CheckBox13.Enabled = param
            .pf1_p4_rsun_CheckBox14.Enabled = param
            .pf1_p4_do_Combo.Enabled = param
            .pf1_p4_record_Combo.Enabled = param
            .pf1_p4_do_Text.Enabled = param
            .pf1_p4_record_Text.Enabled = param
        End With
        'dodefault()
        'this.parent.location_combo.setfocus()

    End Sub
    Private Sub DataGrid2_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid2.CurrentCellChanged
        'If Me.TabPage4.Visible Then 'thisform.pageframe1.pagecount > 3 Then
        '    'allstaffrow = 0
        '    'allstaffelem=ascan(allstaff,thisform.pageframe1.page4.gsel7.dataray[max(1,thisform.pageframe1.page4.gsel7.list.listindex),28])
        '    'If allstaffelem > 0 Then
        '    '    allstaffrow = asubscript(allStaff, allstaffelem, 1)
        '    'End If
        '    'thisform.pageframe1.page4.resp_combo.listindex = allstaffrow
        '    'this.parent.refreshthis()
        '    Dim z As Integer
        '    For z = 0 To allStaff.GetUpperBound(0)
        '        If allStaff(z, 1) = dsSched.Tables("Sched").Rows(Me.DataGrid2.CurrentRowIndex)(27) Then
        '            Me.pf1_p4_resp_Combo.SelectedIndex = z
        '            Exit For
        '        End If
        '    Next
        'End If
        SchedResp()
    End Sub

    Private Sub pf1_p4_time_Text_ValueChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles pf1_p4_time_Text.ValueChanged
        '?if subs(this.value,2,1)=":" and  val(subs(this.value,1,1))>0
        '?    this.value = Str(Val(subs(this.value, 1, 1)), 2) + ":" + subs(this.value, 4)
        '?    this.refresh()
        '?    this.selstart = 3
        '?End If
        '?if subs(this.value,1,1)="0" and  val(subs(this.value,1,2))>0
        '?    this.value = Str(Val(subs(this.value, 1, 2)), 2) + ":" + subs(this.value, 4)
        '?    this.refresh()
        '?    this.selstart = 3
        '?End If
        'this.parent.gsel7.dataray[this.parent.gsel7.list.listindex,27] = this.parent.gsel7.dataray[this.parent.gsel7.list.listindex,5]
        'dsSched.Tables("Sched").Rows(Me.DataGrid2.CurrentRowIndex)(26) = dsSched.Tables("Sched").Rows(Me.DataGrid2.CurrentRowIndex)(4)
    End Sub

    Private Sub pf1_p4_mon_CheckBox1_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles pf1_p4_mon_CheckBox1.CheckedChanged
        With Me
            If .pf1_p4_rmon_CheckBox8.CheckState = True And Not .pf1_p4_mon_CheckBox1.CheckState = True Then
                .pf1_p4_rmon_CheckBox8.CheckState = False
                '.rmon_checkbox8.refresh()
            End If
        End With

    End Sub

    Private Sub pf1_p4_tues_CheckBox2_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles pf1_p4_tues_CheckBox2.CheckedChanged
        With Me
            If .pf1_p4_rtues_CheckBox9.CheckState = True And Not .pf1_p4_tues_CheckBox2.CheckState = True Then
                .pf1_p4_rtues_CheckBox9.CheckState = False
                '.rtues_checkbox9.refresh()
            End If
        End With

    End Sub

    Private Sub pf1_p4_wed_CheckBox3_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles pf1_p4_wed_CheckBox3.CheckedChanged
        With Me
            If .pf1_p4_rwed_CheckBox10.CheckState = True And Not .pf1_p4_wed_CheckBox3.CheckState = True Then
                .pf1_p4_rwed_CheckBox10.CheckState = False
                '.pf1_p4_rwed_CheckBox10.Refresh()
            End If
        End With

    End Sub

    Private Sub pf1_p4_thur_checkbox4_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles pf1_p4_thur_checkbox4.CheckedChanged
        With Me
            If .pf1_p4_rthur_CheckBox11.CheckState = True And Not .pf1_p4_thur_checkbox4.CheckState = True Then
                .pf1_p4_rthur_CheckBox11.Checked = False
                '.pf1_p4_rthur_checkbox11.refresh()
            End If
        End With

    End Sub

    Private Sub pf1_p4_fri_CheckBox5_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles pf1_p4_fri_CheckBox5.CheckedChanged
        With Me
            If .pf1_p4_rfri_CheckBox12.CheckState = True And Not .pf1_p4_fri_CheckBox5.CheckState = True Then
                .pf1_p4_rfri_CheckBox12.Checked = False
                '.pf1_p4_rfri_checkbox12.refresh()
            End If
        End With

    End Sub

    Private Sub pf1_p4_sat_CheckBox6_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles pf1_p4_sat_CheckBox6.CheckedChanged
        With Me
            If .pf1_p4_rsat_CheckBox13.CheckState = True And Not .pf1_p4_sat_CheckBox6.CheckState = True Then
                .pf1_p4_rsat_CheckBox13.Checked = False
                '.pf1_p4_rsat_checkbox13.refresh()
            End If
        End With
    End Sub

    Private Sub pf1_p4_sun_CheckBox7_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles pf1_p4_sun_CheckBox7.CheckedChanged
        With Me
            If .pf1_p4_rsun_CheckBox14.CheckState = True And Not .pf1_p4_sun_CheckBox7.CheckState = True Then
                .pf1_p4_rsun_CheckBox14.Checked = False
                '.pf1_p4_rsun_checkbox14.refresh()
            End If
        End With

    End Sub

    Private Sub pf1_p4_rmon_CheckBox8_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles pf1_p4_rmon_CheckBox8.CheckedChanged
        If Me.pf1_p4_rmon_CheckBox8.CheckState = True Then
            Me.pf1_p4_mon_CheckBox1.Checked = True
        End If

    End Sub

    Private Sub pf1_p4_rtues_CheckBox9_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles pf1_p4_rtues_CheckBox9.CheckedChanged
        If Me.pf1_p4_rtues_CheckBox9.CheckState = True Then
            Me.pf1_p4_tues_CheckBox2.Checked = True
        End If

    End Sub

    Private Sub pf1_p4_rwed_CheckBox10_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles pf1_p4_rwed_CheckBox10.CheckedChanged
        If Me.pf1_p4_rwed_CheckBox10.CheckState = True Then
            Me.pf1_p4_wed_CheckBox3.Checked = True
        End If

    End Sub

    Private Sub pf1_p4_rthur_CheckBox11_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles pf1_p4_rthur_CheckBox11.CheckedChanged
        If Me.pf1_p4_rthur_CheckBox11.CheckState = True Then
            Me.pf1_p4_thur_checkbox4.Checked = True
        End If

    End Sub

    Private Sub pf1_p4_rfri_CheckBox12_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles pf1_p4_rfri_CheckBox12.CheckedChanged
        If Me.pf1_p4_rfri_CheckBox12.CheckState = True Then
            Me.pf1_p4_fri_CheckBox5.Checked = True
        End If

    End Sub

    Private Sub pf1_p4_rsat_CheckBox13_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles pf1_p4_rsat_CheckBox13.CheckedChanged
        If Me.pf1_p4_rsat_CheckBox13.CheckState = True Then
            Me.pf1_p4_sat_CheckBox6.Checked = True
        End If

    End Sub

    Private Sub pf1_p4_rsun_CheckBox14_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles pf1_p4_rsun_CheckBox14.CheckedChanged
        If Me.pf1_p4_rsun_CheckBox14.CheckState = True Then
            Me.pf1_p4_sun_CheckBox7.Checked = True
        End If

    End Sub

    Private Sub pf1_p4_objno_Combo_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles pf1_p4_objno_Combo.SelectedIndexChanged
        If Not past Then
            dsSched.Tables("Sched").Rows(Me.DataGrid2.CurrentRowIndex)(28) = objnoray(Me.pf1_p4_objno_Combo.SelectedIndex, 1)
        End If

    End Sub

    Private Sub pf1_p4_resp_Combo_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles pf1_p4_resp_Combo.SelectedIndexChanged
        Dim z As Integer
        For z = 0 To allStaff.GetUpperBound(0)
            If allStaff(z).StaffName.Trim = Me.pf1_p4_resp_Combo.Text.Trim Then
                dsSched.Tables("Sched").Rows(Me.DataGrid2.CurrentRowIndex)(27) = allStaff(z).StaffKey
                Exit For
            End If
        Next
    End Sub
    Private Sub pf1_p4_Spinner1_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs) Handles pf1_p4_Spinner1.Validating
        TimeClash()
    End Sub
    Private Sub pf1_p4_Spinner2_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs) Handles pf1_p4_Spinner2.Validating
        TimeClash()
    End Sub
    Private Sub TimeClash()
        '        Dim foundaclash, onsameday, thisclashed As Boolean
        '        Dim thisindex, ztime As Integer
        '        Dim clashers As String
        '        Dim IStart As Date
        '        foundaclash = False
        '        With Me
        '  IStart='ctot(dtoc(date())+" "+.parent.Time_text.Value)
        '            IEnd = IStart + (.Parent.Spinner1.Value * 60 * 60) + (.Parent.Spinner2.Value * 60)
        '            '* time=5, hours=6, minutes=7
        '            thisindex = .list.ListIndex
        '            clashers = ""
        '            For ztime = 1 To .rowcount
        '                If .not.thisindex = ztime Then
        '                    onsameday = False
        '                    thisclashed = False
        '                    For zdow = 8 To 14
        '        if .dataray[thisindex,zdow] .and. .dataray[ztime,zdow]
        '                            onsameday = True
        '                        End If
        '                    Next
        '                    If onsameday Then
        '        UStart=ctot(dtoc(date())+' '+.dataray[ztime,5])
        '        UEnd=UStart+(.dataray[ztime,6]*60*60)+(.dataray[ztime,7]*60)
        '        if IEnd>Ustart .and. IStart<=UStart
        '                            foundaclash = True
        '                            thisclashed = True
        '                        End If
        '        if UEnd>Istart .and. UStart<=IStart
        '                            foundaclash = True
        '                            thisclashed = True
        '                        End If
        '                        If thisclashed = True Then
        '          clashers=clashers+trim(.dataray[ztime,1])+' '+trim(.dataray[ztime,2])+' '+.dataray[ztime,5]+chr(13)+chr(10)
        '                        End If
        '                    End If
        '                End If
        '            Next
        '            If foundaclash Then
        '    if set("MESSAGE",1)="Conflict Resolved"
        '      set Message to
        '                End If
        '    newdatatocheck = thisform.clashtime<>.parent.Time_text.Value .or. thisform.clashdurationmn<>.Parent.Spinner2.Value .or. thisform.clashdurationhr<>.Parent.Spinner1.Value
        '    if newdatatocheck .or. .not. thisform.clash_told
        '                    timedmessage("Please Note: At least one other schedule item overlaps with this one:" + Chr(13) + Chr(10) + clashers)
        '                    thisform.clash_told = True
        '                    thisform.clashtime = .Parent.Time_text.Value
        '                    thisform.clashdurationmn = .Parent.Spinner2.Value
        '                    thisform.clashdurationhr = .Parent.Spinner1.Value
        '                End If
        '            End If
        '        End With
        'if thisform.clash_told .and. .not. foundaclash
        '  set Message to "Conflict Resolved"
        '        End If

    End Sub
    Private Sub pf1_p1_Text3_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles pf1_p1_Text3.GotFocus
        TextToCheck = Me.pf1_p1_Text3.Text
        ControlBeingChecked = Me.pf1_p1_Text3
        MyBase.btnSpellChkr.Enabled = True
    End Sub
    Private Sub pf1_p1_Text4_GotFocus(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles pf1_p1_Text4.GotFocus
        TextToCheck = Me.pf1_p1_Text4.Text
        ControlBeingChecked = Me.pf1_p1_Text4
        MyBase.btnSpellChkr.Enabled = True
    End Sub
    Private Sub pf1_p1_Text1_GotFocus(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles pf1_p1_Text1.GotFocus
        TextToCheck = Me.pf1_p1_Text1.Text
        ControlBeingChecked = Me.pf1_p1_Text1
        MyBase.btnSpellChkr.Enabled = True
    End Sub
    Private Sub Edit1_GotFocus(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Edit1.GotFocus
        TextToCheck = Me.Edit1.Text
        ControlBeingChecked = Me.Edit1
        MyBase.btnSpellChkr.Enabled = True
    End Sub
    Private Sub pf2_p1_Edit1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles pf2_p1_Edit1.GotFocus
        TextToCheck = Me.pf2_p1_Edit1.Text
        ControlBeingChecked = Me.pf2_p1_Edit1
        MyBase.btnSpellChkr.Enabled = True
    End Sub
    Private Sub pf2_p2_Edit1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles pf2_p2_Edit1.GotFocus
        TextToCheck = Me.pf2_p2_Edit1.Text
        ControlBeingChecked = Me.pf2_p2_Edit1
        MyBase.btnSpellChkr.Enabled = True
    End Sub
    Private Sub pf2_p3_Edit1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles pf2_p3_Edit1.GotFocus
        TextToCheck = Me.pf2_p3_Edit1.Text
        ControlBeingChecked = Me.pf2_p3_Edit1
        MyBase.btnSpellChkr.Enabled = True
    End Sub
    Private Sub pf2_p4_Edit1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles pf2_p4_Edit1.GotFocus
        TextToCheck = Me.pf2_p4_Edit1.Text
        ControlBeingChecked = Me.pf2_p4_Edit1
        MyBase.btnSpellChkr.Enabled = True
    End Sub
    Private Sub pf2_p1_Edit5_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles pf2_p5_Edit1.GotFocus
        TextToCheck = Me.pf2_p5_Edit1.Text
        ControlBeingChecked = Me.pf2_p5_Edit1
        MyBase.btnSpellChkr.Enabled = True
    End Sub
    Private Sub pf2_p6_Edit1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles pf2_p6_Edit1.GotFocus
        TextToCheck = Me.pf2_p6_Edit1.Text
        ControlBeingChecked = Me.pf2_p6_Edit1
        MyBase.btnSpellChkr.Enabled = True
    End Sub
    Private Sub pf1_p2_Text1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles pf1_p2_Text1.GotFocus
        TextToCheck = Me.pf1_p2_Text1.Text
        ControlBeingChecked = Me.pf1_p2_Text1
        MyBase.btnSpellChkr.Enabled = True
    End Sub
    Private Sub pf1_p2_Edit1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles pf1_p2_Edit1.GotFocus
        TextToCheck = Me.pf1_p2_Edit1.Text
        ControlBeingChecked = Me.pf1_p2_Edit1
        MyBase.btnSpellChkr.Enabled = True
    End Sub
    Private Sub pf1_p2_Edit1_LostFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles pf1_p2_Edit1.LostFocus
        SeeRightFields()
        Dim sourcecol, sourcecol2 As Integer
        Dim delimStr As String = Chr(13)
        Dim cr As Char() = delimStr.ToCharArray()
        Dim workarray As String()
        If dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(13) = 1 _
        Or dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(8) = 1 Then
            sourcecol = 12
            sourcecol2 = 13
        Else
            sourcecol = 31
            sourcecol2 = 32
        End If
        workarray = pf1_p2_Edit1.Text.Split(cr)
        Dim zz, zzz As Integer
        For zz = workarray.GetUpperBound(0) To 0 Step -1
            If workarray(zz) <> "" Then
                If workarray(zz).Chars(0) = Chr(10) Then
                    workarray(zz) = workarray(zz).Remove(0, 1)
                End If
            End If
            'If workarray(zz) = "" Then
            '    For zzz = zz To workarray.GetUpperBound(0)
            '        workarray(zzz) = workarray(zzz + 1)
            '    Next
            '    ReDim workarray(workarray.GetUpperBound(0) - 1)
            'End If
        Next
        pf1_p2_Edit1.Text = ""
        For zz = 0 To workarray.GetUpperBound(0)
            If workarray(zz) <> "" Then
                pf1_p2_Edit1.Text = pf1_p2_Edit1.Text & workarray(zz) & Chr(13) & Chr(10)
            End If
        Next
        '.dataray[max(1,.list.listindex),sourcecol2]=ct
        dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(sourcecol2) = workarray.GetUpperBound(0) + 1
        'if thisform.pageframe1.page2.optiongroup1.value=1 and  thisform.pageframe1.page2.optiongroup4.value=2 and  ""<>trim(this.value)  and  ""<>trim(this.parent.edit2.value)
        If Me.pf1_p2_og1_Option1.Checked And Me.pf1_p2_og4_Option2.Checked _
        And "" <> pf1_p2_Edit1.Text.Trim And "" <> pf1_p2_Edit2.Text.Trim Then
            'thisform.gsel1.dataray[max(1,thisform.gsel1.list.ListIndex),34]=true
            dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(33) = True
        Else
            'thisform.gsel1.dataray[max(1,thisform.gsel1.list.ListIndex),34]=false
            dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(33) = False
        End If
    End Sub
    Private Sub pf1_p2_Edit2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles pf1_p2_Edit2.GotFocus
        TextToCheck = Me.pf1_p2_Edit2.Text
        ControlBeingChecked = Me.pf1_p2_Edit2
        MyBase.btnSpellChkr.Enabled = True
    End Sub
    Private Sub pf1_p2_Edit2_LostFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles pf1_p2_Edit2.LostFocus
        'count perf. levels, get rid of blank lines, store count to perflevelcount field.
        Dim delimStr As String = Chr(13)
        Dim cr As Char() = delimStr.ToCharArray()
        Dim workarray As String()
        workarray = pf1_p2_Edit2.Text.Split(cr)
        Dim zz, zzz As Integer
        For zz = workarray.GetUpperBound(0) To 0 Step -1
            If workarray(zz) <> "" Then
                If workarray(zz).Chars(0) = Chr(10) Then
                    workarray(zz) = workarray(zz).Remove(0, 1)
                End If
            End If
            If workarray(zz) = "" Then
                For zzz = zz To workarray.GetUpperBound(0)
                    workarray(zzz) = workarray(zzz + 1)
                Next
                ReDim workarray(workarray.GetUpperBound(0) - 1)
            End If
        Next
        pf1_p2_Edit2.Text = ""
        For zzz = zz To workarray.GetUpperBound(0)
            pf1_p2_Edit2.Text = pf1_p2_Edit2.Text & workarray(zz) & Chr(13) & Chr(10)
        Next
        ' set datagrid column 17 (16) for count
        ' set datagrid column 34 (33) for totaltask boolean

        'thisform.gsel1.dataray[max(1,thisform.gsel1.list.listindex),17]=ct
        dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(16) = workarray.GetUpperBound(0) + 1
        'if thisform.pageframe1.page2.optiongroup1.value=1 and  thisform.pageframe1.page2.optiongroup4.value=2 and  ""<>trim(this.value)  and  ""<>trim(this.parent.edit1.value)
        If Me.pf1_p2_og1_Option1.Checked And Me.pf1_p2_og4_Option2.Checked _
        And "" <> pf1_p2_Edit2.Text.Trim And "" <> pf1_p2_Edit1.Text.Trim Then
            'thisform.gsel1.dataray[max(1,thisform.gsel1.list.ListIndex),34]=true
            dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(33) = True
        Else
            'thisform.gsel1.dataray[max(1,thisform.gsel1.list.ListIndex),34]=false
            dsTrainObj.Tables("TrainObj").Rows(Me.DataGrid1.CurrentRowIndex)(33) = False
        End If

    End Sub
    Private Sub pf1_p3_Edit1_GotFocus(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles pf1_p3_Edit1.GotFocus
        TextToCheck = Me.pf1_p3_Edit1.Text
        ControlBeingChecked = Me.pf1_p3_Edit1
        MyBase.btnSpellChkr.Enabled = True
    End Sub
    Private Sub pf1_p4_progtitle_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles pf1_p4_progtitle_Text.GotFocus
        TextToCheck = Me.pf1_p4_progtitle_Text.Text
        ControlBeingChecked = Me.pf1_p4_progtitle_Text
        MyBase.btnSpellChkr.Enabled = True
    End Sub
    Private Sub InitSelectedProg()
        SelectedProg.ProgLibObjNo = ""
        SelectedProg.ProgLibProgTitle = ""
        SelectedProg.ProgLibCondition = ""
        SelectedProg.ProgLibObjective = ""
        SelectedProg.ProgLibCriteriMon = 0
        SelectedProg.ProgLibCriteriLas = 0
        SelectedProg.ProgLibCriteriPer = ""
        SelectedProg.ProgLibStrategy = ""
        SelectedProg.ProgLibProgMeasur = 0
        SelectedProg.ProgLibData = ""
        SelectedProg.ProgLibIncrease = False
        SelectedProg.ProgLibTaskAnal = ""
        SelectedProg.ProgLibTaskAnalCount = 0
        SelectedProg.ProgLibChainType = 0
        SelectedProg.ProgLibIndepYesNo = False
        SelectedProg.ProgLibPerfLevel = ""
        SelectedProg.ProgLibPerfLevelCount = 0
        SelectedProg.ProgLibEvalMon = 0
        SelectedProg.ProgLibEvalDay = 0
        SelectedProg.ProgLibStartDate = #1/1/1900#
        SelectedProg.ProgLibTarget = #1/1/1900#
        SelectedProg.ProgLibCompleted = #1/1/1900#
        SelectedProg.ProgLibPriority = False
        SelectedProg.ProgLibIs_Service = False
        SelectedProg.ProgLibUseBaseLin = False
        SelectedProg.ProgLibBaseStep = 0
        SelectedProg.ProgLibUseSubTarg = False
        SelectedProg.ProgLibSubTarStep = 0
        SelectedProg.ProgLibResp_key = 0
        SelectedProg.ProgLibDiscipline = ""
        SelectedProg.ProgLibProgSteps = ""
        SelectedProg.ProgLibProgStepsCount = 0
        SelectedProg.ProgLibTotalTask = False
        SelectedProg.ProgLibEnv_factor = False
        SelectedProg.ProgLibAmplified = ""
        SelectedProg.ProgLibGoalNo = ""
        SelectedProg.ProgLibResFull = ""
        SelectedProg.ProgLibIs_current = False
        SelectedProg.ProgLibLongGoal = ""
        SelectedProg.ProgLibTitle = ""
        SelectedProg.ProgLibStatus = ""
        SelectedProg.ProgLibCriteria = ""
        SelectedProg.ProgLibTermDate = #1/1/1900#
        SelectedProg.ProgLibStrategy2 = ""
        SelectedProg.ProgLibStrategy3 = ""
        SelectedProg.ProgLibStrategy4 = ""
        SelectedProg.ProgLibStrategy5 = ""
        SelectedProg.ProgLibStrategy6 = ""
        SelectedProg.ProgLibEvalMethod = ""
        SelectedProg.ProgLibHasProgram = False
        SelectedProg.ProgLibRevFirst = ""
        SelectedProg.ProgLibRevLast = ""
        SelectedProg.ProgLibObj_key = 0

    End Sub

    Private Sub DataGrid1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid1.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub g1Insert_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1Insert.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub
    Private Sub g1Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1Edit.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub
    Private Sub g1Delete_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1Delete.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub
    Private Sub g1Options_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1Options.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub
    Private Sub g1Custom_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1Custom.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub
    Private Sub g1Done_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1Done.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub
    Private Sub g1OK_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1OK.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub
    Private Sub g1Cancel_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1Cancel.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub DataGrid2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid2.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub g2Insert_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g2Insert.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub
    Private Sub g2Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g2Edit.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub
    Private Sub g2Delete_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g2Delete.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub
    Private Sub g2OK_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g2OK.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub
    Private Sub g2Cancel_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g2Cancel.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub pf1_p1_Combo2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles pf1_p1_Combo2.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub pf1_p2_og1_Option1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles pf1_p2_og1_Option1.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub pf1_p2_og1_Option2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles pf1_p2_og1_Option2.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub pf1_p2_og4_Option2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles pf1_p2_og4_Option2.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub pf1_p2_og4_Option1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles pf1_p2_og4_Option1.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub pf1_p2_og3_Option1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles pf1_p2_og3_Option1.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub pf1_p2_og3_Option2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles pf1_p2_og3_Option2.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub pf1_p2_og3_Option3_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles pf1_p2_og3_Option3.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub pf1_p2_og2_Option1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles pf1_p2_og2_Option1.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub pf1_p2_og2_Option2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles pf1_p2_og2_Option2.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub pf1_p3_Spinner1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles pf1_p3_Spinner1.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub pf1_p3_Combo1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles pf1_p3_Combo1.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub pf1_p3_Text1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles pf1_p3_Text1.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub pf1_p3_Text2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles pf1_p3_Text2.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub pf1_p3_Text3_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles pf1_p3_Text3.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub pf1_p3_Text6_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles pf1_p3_Text6.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub pf1_p3_Check1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles pf1_p3_Check1.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub pf1_p3_Check4_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles pf1_p3_Check4.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub pf1_p3_Check3_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles pf1_p3_Check3.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub pf1_p3_Text4_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles pf1_p3_Text4.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub pf1_p3_Check2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles pf1_p3_Check2.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub pf1_p3_Pickfly1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles pf1_p3_Pickfly1.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub
End Class

