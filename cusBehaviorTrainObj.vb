Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection
Public Class cusBehaviorTrainObj
    Friend WithEvents oMainForm As PPSDotNet.Form1
    Private oTrainObj As cntTrainObj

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
    Private TrainObjInsertCmd As OdbcCommand
    Private TrainObjUpdateCommand As OdbcCommand
    Private TrainObjDeleteCommand As OdbcCommand
    Private RecommendInsertCommand As OdbcCommand
    Private RecommendUpdateCommand As OdbcCommand
    Private RecommendDeleteCommand As OdbcCommand

    'Transactions
    Private SchedTrans As OdbcTransaction
    Private TrainObjTrans As OdbcTransaction

    'Transaction Flags
    Private TrainObjTransCommitted As Boolean
    Private SchedTransCommitted As Boolean

    Public fromgoalsnum, fromgoalssonum
    Private labname, labelname
    Public formpast, formcap, formcp As String
    ' Data Tables
    Public AllStaffTable As New DataTable
    '
    Private inedit As Boolean
    Private inload As Boolean
    Private inSchededit As Boolean
    Private just As Boolean
    Private entire As Boolean
    Private justthis As Boolean
    Private clash_told As Boolean
    Public PriorityRay(2) As String
    Public toStatusRay(5) As String
    'Public allservobj(0, 3)
    'Public allservobj2(0, 1)
    'Public alltobj(0, 3)
    'Public alltobj2(0, 1)
    'Public allassisdev(0, 1)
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

    Private nCurrentCli As Integer = -9

    Friend Sub ActionOnTrainObj_Load(ByRef oCtrl As cntTrainObj, ByRef oForm As PPSDotNet.Form1)

        oTrainObj = oCtrl
        oMainForm = oForm

        If openclikey <> nCurrentCli Then
            If nCurrentCli = -9 Then

                ' Bind the various container controls 
                ' to procedures of this class
                '------------------------------------
                PerformLogicBindings()

                GetTabLabels()
                LoadScheduleLoc()
                LoadTrainObjData()
                If Not past Then
                    LoadSchedule()
                End If

                FormatContainer()
            Else
                GetTabLabels()
                LoadScheduleLoc()
                LoadTrainObjData()
                If Not past Then
                    LoadSchedule()
                End If
            End If

            nCurrentCli = openclikey

        Else
            StartTrainObjTransaction()
            StartSchedTransaction()
        End If

        With oTrainObj
            .Visible = True

        End With 'oTrainObj


        inload = False
        oTrainObj.btnSpellChkr.Enabled = False

    End Sub 'ActionOnTrainObj_Load

    Private Sub FormatContainer()

        With oTrainObj
            .Visible = False
            inload = True
            DeferredUpdateCount = -1
            TrainObjTransCommitted = True
            SchedTransCommitted = True
            inedit = False

            .TabPage1.Visible = True
            .TabPage2.Visible = True
            .TabPage3.Visible = True
            .TabPage4.Visible = True
            perses(0) = "Periods"
            perses(1) = "Sessions"
            toStatusRay(0) = ""
            toStatusRay(1) = "Proposed"
            toStatusRay(2) = "Approved"
            toStatusRay(3) = "Approved (start later)"
            toStatusRay(4) = "Disapproved"
            toStatusRay(5) = "Discontinued"

            Dim tq As String
            If past Then
                'helpvect = "OBJHIST"
                formpast = "Past "
                formcap = mkplural(ReferToTrain)
                formcp = " for "
                .Text = formpast + formcap + formcp + openfirst + " " + openmiddle + " " + openlast
                .GSel1.HasCustom = True
            Else
                'helpvect = "TRAINOBJ"
                formcap = mkplural(ReferToTrain)
                formcp = " for "
                .Text = formcap + formcp + openfirst + " " + openmiddle + " " + openlast
                .GSel1.HasCustom = False
            End If

            .pf1_p1_Combo2.DataSource = perses

            AllStaffTable.Columns.Add("StaffName")
            AllStaffTable.Columns.Add("StaffKey")
            Dim r As Integer
            For r = 0 To allStaff.GetUpperBound(0)
                AllStaffTable.Rows.Add(New Object() {allStaff(r).StaffName, allStaff(r).StaffKey})
            Next
            .pf1_p3_Combo2.DataSource = AllStaffTable
            .pf1_p3_Combo2.DisplayMember = "StaffName"
            .pf1_p3_Combo2.ValueMember = "StaffKey"
            .pf1_p3_Pickfly1.DataSource = alldisc
            .Gsel1.DataGrid.DataSource = dsTrainObj
            .Gsel1.DataGrid.DataMember = "TrainObj"

            '	0.	objectiv.objno,
            '	1.	progtitle,
            .pf1_p1_Text3.DataBindings.Add("Text", dsTrainObj, "TrainObj.condition") '2.	condition,
            .pf1_p1_Text4.DataBindings.Add("Text", dsTrainObj, "TrainObj.objective") '3.	objective,
            .pf1_p1_Text5.DataBindings.Add("Text", dsTrainObj, "TrainObj.criterimon") ' 4. criterimon,
            .pf1_p1_Text6.DataBindings.Add("Text", dsTrainObj, "TrainObj.criterilas") ' 5. criterilas,
            .pf1_p1_Combo2.DataBindings.Add("Text", dsTrainObj, "TrainObj.criteriper") '	6.	criteriper,
            .Edit1.DataBindings.Add("Text", dsTrainObj, "TrainObj.strategy") '	7.	strategy,
            .pf2_p1_Edit1.DataBindings.Add("Text", dsTrainObj, "TrainObj.strategy") '	7.	strategy,
            '.pf1_p2_OptionGroup1.DataBindings.Add("Checked", dsTrainObj, "TrainObj.progmeasur") '	8.	progmeasur,
            '.pf1_p2_og1_Option1.DataBindings.Add("Checked", dsTrainObj, "TrainObj.progmeasur") '	8.	progmeasur,
            '.pf1_p2_og1_Option2.DataBindings.Add("Checked", dsTrainObj, "TrainObj.progmeasur") '	8.	progmeasur,
            .pf1_p2_Text1.DataBindings.Add("Text", dsTrainObj, "TrainObj.data") '	9.	data,
            '	10.	increase,
            .pf1_p2_Edit1.DataBindings.Add("Text", dsTrainObj, "TrainObj.taskanal") '	11.	taskanal,
            '	12.	taskanalcount,
            '.pf1_p2_OptionGroup3.DataBindings.Add("Checked", dsTrainObj, "TrainObj.chaintype") '	13.	chaintype,
            '.pf1_p2_og3_Option1.DataBindings.Add("Checked", dsTrainObj, "TrainObj.chaintype") '	13.	chaintype,
            '.pf1_p2_og3_Option2.DataBindings.Add("Checked", dsTrainObj, "TrainObj.chaintype") '	13.	chaintype,
            '.pf1_p2_og3_Option3.DataBindings.Add("Checked", dsTrainObj, "TrainObj.chaintype") '	13.	chaintype,
            '.pf1_p2_og2_Option2.DataBindings.Add("Checked", dsTrainObj, "TrainObj.indepyesno") '	14.	indepyesno,
            '.pf1_p2_og2_Option1.DataBindings.Add("Checked", dsTrainObj, "TrainObj.indepyesno") '	14.	indepyesno,
            '.pf1_p2_Edit2.controlsource = "thisform.gsel1.dataray[max(1,thisform.gsel1.list.listindex),16]"
            .pf1_p2_Edit2.DataBindings.Add("Text", dsTrainObj, "TrainObj.perflevel") '	15.	perflevel,
            '	16.	perflevelcount,
            '	17.	evalmon,
            '	18.	evalday,
            .pf1_p3_Text1.DataBindings.Add("Value", dsTrainObj, "TrainObj.startdate") '	19.	objectiv.startdate,
            .pf1_p3_Text2.DataBindings.Add("Value", dsTrainObj, "TrainObj.target") '	20.	objectiv.target
            .pf1_p3_Text3.DataBindings.Add("Value", dsTrainObj, "TrainObj.completed") '	21.	objectiv.completed,
            .pf1_p3_Check1.DataBindings.Add("Checked", dsTrainObj, "TrainObj.priority") '	22.	priority,
            .pf1_p3_Check4.DataBindings.Add("Checked", dsTrainObj, "TrainObj.is_service") '	23.	is_service,
            .pf1_p3_Check3.DataBindings.Add("Checked", dsTrainObj, "TrainObj.usebaselin") '	24.	usebaselin,
            .pf1_p3_Text4.DataBindings.Add("Text", dsTrainObj, "TrainObj.basestep") '	25.	basestep,
            .pf1_p3_Check2.DataBindings.Add("Checked", dsTrainObj, "TrainObj.usesubtarg") '	26.	usesubtarg,
            .pf1_p3_Text5.DataBindings.Add("Text", dsTrainObj, "TrainObj.subtarstep") '	27.	subtarstep,
            '	28.	objectiv.resp_key,
            .pf1_p3_Combo1.DataBindings.Add("Text", dsTrainObj, "TrainObj.discipline") '	29.	objectiv.discipline,
            '	30.	progsteps,
            '	31.	progstepscount,
            '	32.	objectiv.totaltask,
            '	33.	objectiv.env_factor,
            '	34.	'' as goals.amplified,
            '	35.	'' as goals.goalno,
            '	36.	rtrim(staff.llast)+', '+rtrim(staff.ffirst)+' '+staff.middle as resfull,
            '	37.	objectiv.is_current,
            .pf1_p3_Edit1.DataBindings.Add("Text", dsTrainObj, "TrainObj.longgoal") '	38.	objectiv.longgoal,
            '	39.	'' as goals.title, (replacint reason,)
            .pf1_p3_Combo3.DataBindings.Add("Text", dsTrainObj, "TrainObj.status") '	40.	objectiv.status,
            .pf1_p3_Combo3.DataSource = toStatusRay
            .pf1_p3_Combo3.DisplayMember = "status"
            .pf1_p1_Text1.DataBindings.Add("Text", dsTrainObj, "TrainObj.criteria") '41. objectiv.criteria,
            .pf1_p3_Text6.DataBindings.Add("Value", dsTrainObj, "TrainObj.termdate") '	42.	objectiv.termdate,
            If TabCount > 1 Then
                .pf2_p2_Edit1.DataBindings.Add("Text", dsTrainObj, "TrainObj.strategy2") '	43.	objectiv.strategy2,
                If TabCount > 2 Then
                    .pf2_p3_Edit1.DataBindings.Add("Text", dsTrainObj, "TrainObj.strategy3") '	44.	objectiv.strategy3,
                    If TabCount > 3 Then
                        .pf2_p4_Edit1.DataBindings.Add("Text", dsTrainObj, "TrainObj.strategy4") '	45.	objectiv.strategy4,
                        If TabCount > 4 Then
                            .pf2_p5_Edit1.DataBindings.Add("Text", dsTrainObj, "TrainObj.strategy5") '	46.	objectiv.strategy5,
                            If TabCount > 5 Then
                                .pf2_p6_Edit1.DataBindings.Add("Text", dsTrainObj, "TrainObj.strategy6") '	47.	objectiv.strategy6,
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

            FormatGsel("TrainObj", .GSel1)

            Dim myDataCol As New DataGridTextBoxColumn
            Dim myDataCol2 As New DataGridTextBoxColumn
            Dim myDataCol3 As New DataGridTextBoxColumn
            myDataCol.HeaderText = "ObjNo."
            myDataCol.MappingName = "objno"
            myDataCol.Width = 0.1 * .Gsel1.DataGrid.Width
            ts1.GridColumnStyles.Add(myDataCol)
            myDataCol2.HeaderText = "Title"
            myDataCol2.MappingName = "progtitle"
            myDataCol2.Width = 0.8 * .Gsel1.DataGrid.Width
            ts1.GridColumnStyles.Add(myDataCol2)
            ts1.GridColumnStyles.Add(myDataCol3)
            .Gsel1.DataGrid.TableStyles.Add(ts1)

            .Gsel1.DataGrid.CaptionVisible = False
            .Gsel1.gInsert.Enabled = permitted("Objectiv", "Insert")
            .Gsel1.gEdit.Enabled = permitted("Objectiv", "Update")
            .Gsel1.gDelete.Enabled = permitted("Objectiv", "Delete")
            .Gsel1.gCustom.Visible = False
            .Gsel1.gOptions.Visible = False
            '.Gsel1.gDone.Visible = False
            If past Then
                If .Gsel1.gDelete.Enabled Then
                    .Gsel1.gCustom.Visible = True
                Else
                    .Gsel1.gCustom.Visible = False
                End If
            End If

            'If past And .Gsel1.gDelete.Enabled Then
            '    .Gsel1.gInsert.Width = .Gsel1.DataGrid.Width * 0.25
            '    .Gsel1.gEdit.Left = .Gsel1.gInsert.Left + .Gsel1.gInsert.Width '+ 1
            '    .Gsel1.gEdit.Width = .Gsel1.DataGrid.Width * 0.25
            '    .Gsel1.gDelete.Width = .Gsel1.DataGrid.Width * 0.25
            '    .Gsel1.gDelete.Left = .Gsel1.gEdit.Left + .Gsel1.gEdit.Width '+ 1
            '    .Gsel1.gOptions.Width = .Gsel1.DataGrid.Width * 0.25
            '    .Gsel1.gOptions.Left = .Gsel1.gDelete.Left + .Gsel1.gDelete.Width '+ 1
            'Else
            '    .Gsel1.gInsert.Width = .Gsel1.DataGrid.Width * 0.33
            '    .Gsel1.gEdit.Left = .Gsel1.gInsert.Left + .Gsel1.gInsert.Width '+ 1
            '    .Gsel1.gEdit.Width = .Gsel1.DataGrid.Width * 0.33
            '    .Gsel1.gDelete.Width = .Gsel1.DataGrid.Width * 0.33
            '    .Gsel1.gDelete.Left = .Gsel1.gEdit.Left + .Gsel1.gEdit.Width '+ 1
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
                ''oTrainObj.alwaysontop=true
                'If observe Then
                '    thisform.gsel1.list.ListIndex=ascan(thisform.gsel1.dataray,recform.gsel1.dataray[max(1,recform.gsel1.list.listindex),12],1,0,alen(thisform.gsel1.dataray,2),8)
                'Else
                '    g1Insert_Click(sender, e)
                '    thisform.gsel1.textbox2.value = recform.gsel1.textbox1.value
                'End If
            ElseIf FromAssess Then
                ''assessorform.alwaysontop=false
                ''oTrainObj.alwaysontop=true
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
                ''oTrainObj.alwaysontop=true
                'If observe Then
                '    thisform.gsel1.list.ListIndex=ascan(thisform.gsel1.dataray,goalform.gsel2.dataray[max(1,goalform.gsel2.list.listindex),6],1,0,alen(thisform.gsel1.dataray,2),8)
                'Else
                '    thisform.gsel1.binsert.click()
                '    thisform.gsel1.textbox2.value = goalform.gsel2.textbox1.value
                'End If
            ElseIf FromAddAewObjective Then
                Dim sender As System.Object
                Dim e As System.EventArgs
                ActionOn_Gsel1_Insert_Click(sender, e)
            End If
            If past Then
                .TabPage4.Visible = False 'thisform.pageframe1.pagecount = 3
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
                .pf1_p1_Text1.Visible = False
                .pf1_p1_Label3.Visible = False
            Else
                .pf1_p1_Text1.Visible = True
                .pf1_p1_Label3.Visible = True
            End If


            Dim z As Integer
            If TrainObjPage.IndexOf("Add a New Objective") >= 0 Then
                Dim sender As System.Object
                Dim e As System.EventArgs
                ActionOn_Gsel1_Insert_Click(sender, e)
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
                                .GSel1.DataGrid.CurrentRowIndex = y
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
                    ' Set Data Sources for Schedule combo boxes
                    '.pf1_p4_resp_Combo.DataSource = allStaff
                    '
                    .GSel2.DataGrid.DataSource = dsSched
                    .GSel2.DataGrid.DataMember = "Sched"
                    Dim ts2 As New DataGridTableStyle
                    ts2.MappingName = "Sched"

                    FormatGsel("Sched", .GSel2)

                    Dim myDataCol4 As New DataGridTextBoxColumn
                    Dim myDataCol5 As New DataGridTextBoxColumn
                    Dim myDataCol6 As New DataGridTextBoxColumn
                    myDataCol4.HeaderText = "" '"ObjNo."
                    myDataCol4.MappingName = "objno"
                    myDataCol4.Width = 0.15 * .GSel2.DataGrid.Width
                    ts2.GridColumnStyles.Add(myDataCol4)
                    myDataCol5.HeaderText = "" '"Title"
                    myDataCol5.MappingName = "progtitle"
                    myDataCol5.Width = 0.75 * .GSel2.DataGrid.Width
                    ts2.GridColumnStyles.Add(myDataCol5)
                    ts2.GridColumnStyles.Add(myDataCol6)
                    .GSel2.DataGrid.TableStyles.Add(ts2)

                    .GSel2.DataGrid.CaptionVisible = False
                    .GSel2.gInsert.Enabled = permitted("Schedule", "Insert")
                    .GSel2.gEdit.Enabled = permitted("Schedule", "Update")
                    .GSel2.gDelete.Enabled = permitted("Schedule", "Delete")
                    .GSel2.gOK.Visible = False
                    .GSel2.gCancel.Visible = False

                    .pf1_p4_objno_Combo.DataBindings.Add("Text", dsSched, "Sched.objno") '* 0  objno,
                    '***.pf1_p4_objno_Combo.DataSource = objnoray
                    '.pf1_p4_objno_Combo.ValueMember = "objno"
                    .pf1_p4_progtitle_Text.DataBindings.Add("Text", dsSched, "Sched.progtitle") '* 1  progtitle,
                    '* 2  rtrim(staff.last)+', '+rtrim(staff.first)+' '+staff.middle AS resfull,
                    .pf1_p4_location_Combo.DataBindings.Add("Text", dsSched, "Sched.location") '* 3  schedule.location,
                    .pf1_p4_location_Combo.DataSource = schedloc
                    '.pf1_p4_location_Combo.ValueMember = "location"
                    .pf1_p4_time_Text.DataBindings.Add("Text", dsSched, "Sched.t_time") '* 4  t_time,
                    .pf1_p4_Spinner1.DataBindings.Add("Value", dsSched, "Sched.durationhr") '* 5  durationhr,
                    .pf1_p4_Spinner2.DataBindings.Add("Value", dsSched, "Sched.durationmn") '* 6  durationmn,
                    .pf1_p4_mon_CheckBox1.DataBindings.Add("Checked", dsSched, "Sched.monday") '* 7  monday,
                    .pf1_p4_tues_CheckBox2.DataBindings.Add("Checked", dsSched, "Sched.tuesday") '* 8  tuesday,
                    .pf1_p4_wed_CheckBox3.DataBindings.Add("Checked", dsSched, "Sched.wednesday") '* 9  wednesday,
                    .pf1_p4_thur_checkbox4.DataBindings.Add("Checked", dsSched, "Sched.thursday") '* 10 thursday,
                    .pf1_p4_fri_CheckBox5.DataBindings.Add("Checked", dsSched, "Sched.friday") '* 11 friday,
                    .pf1_p4_sat_CheckBox6.DataBindings.Add("Checked", dsSched, "Sched.saturday") '* 12 saturday,
                    .pf1_p4_sun_CheckBox7.DataBindings.Add("Checked", dsSched, "Sched.sunday") '* 13 sunday,
                    .pf1_p4_rmon_CheckBox8.DataBindings.Add("Checked", dsSched, "Sched.rmonday") '* 14 rmonday,
                    .pf1_p4_rtues_CheckBox9.DataBindings.Add("Checked", dsSched, "Sched.rtuesday") '* 15 rtuesday,
                    .pf1_p4_rwed_CheckBox10.DataBindings.Add("Checked", dsSched, "Sched.rwednesday") '* 16 rwednesday,
                    .pf1_p4_rthur_CheckBox11.DataBindings.Add("Checked", dsSched, "Sched.rthursday") '* 17 rthursday, "
                    .pf1_p4_rfri_CheckBox12.DataBindings.Add("Checked", dsSched, "Sched.rfriday") '* 18 rfriday,
                    .pf1_p4_rsat_CheckBox13.DataBindings.Add("Checked", dsSched, "Sched.rsaturday") '* 29 rsaturday,
                    .pf1_p4_rsun_CheckBox14.DataBindings.Add("Checked", dsSched, "Sched.rsunday") '* 20 rsunday,
                    '* 21 recorddata,
                    .pf1_p4_do_Text.DataBindings.Add("Text", dsSched, "Sched.anytime") '* 22 anytime,
                    .pf1_p4_do_Combo.DataBindings.Add("Text", dsSched, "Sched.anyper") '* 23 anyper,
                    .pf1_p4_do_Combo.DataSource = MonDays
                    '.pf1_p4_do_Combo.ValueMember = "anyper"
                    .pf1_p4_record_Text.DataBindings.Add("Text", dsSched, "Sched.ranytime") '* 24 ranytime,
                    .pf1_p4_record_Combo.DataBindings.Add("Text", dsSched, "Sched.ranyper") '* 25 ranyper,
                    .pf1_p4_record_Combo.DataSource = MonDays
                    '.pf1_p4_record_Combo.ValueMember = "ranyper"
                    '* 26 t_time as bogus,
                    .pf1_p4_resp_Combo.DataBindings.Add("Text", dsSched, "Sched.resp_key") '* 27 resp_key,
                    .pf1_p4_resp_Combo.DataSource = AllStaffTable
                    .pf1_p4_resp_Combo.DisplayMember = "StaffName"
                    .pf1_p4_resp_Combo.ValueMember = "StaffKey"
                    SchedResp()
                    '* 28 obj_key,
                    '* 29 sched_key
                    .GSel2.DataGrid.ReadOnly = True
                    .GSel2.DataGrid.Enabled = True
                    .GSel2.DataGrid.AllowNavigation = True
                    .GSel2.gInsert.Enabled = permitted("Schedule", "Insert")
                    .GSel2.gEdit.Enabled = permitted("Schedule", "Update")
                    .GSel2.gDelete.Enabled = permitted("Schedule", "Delete")
                    SchedEnabler(False)
                End If

            End If
            If TabCount > 0 Then
                .TabControl2.SelectedIndex = 0
                '.TabPage5.BringToFront()
            End If
        End With 'oTrainObj

    End Sub
   
    Friend Sub ActionOn_Ok_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)
        Try
            oTrainObj.BindingContext(dsTrainObj.Tables("TrainObj")).EndCurrentEdit()
            'daStaff.Update(dsStaff.Tables("Staff"))
        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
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

        oTrainObj.Visible = False
    End Sub
    'Public Overrides Sub OnSpellChkrClick(ByVal e As System.EventArgs)
    '    MyBase.OnSpellChkrClick(e)
    'End Sub
    Friend Sub ActionOn_Apply_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)
        Try
            oTrainObj.BindingContext(dsSched.Tables(0)).EndCurrentEdit()
        Catch ex As Exception
            MsgBox("Unable to save Schedule changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        dsSched.Tables(0).Rows(oTrainObj.GSel2.DataGrid.CurrentRowIndex).AcceptChanges()

        Try
            oTrainObj.BindingContext(dsTrainObj.Tables("TrainObj")).EndCurrentEdit()
            'daStaff.Update(dsStaff.Tables("Staff"))
        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        '                    daSched.Fill(dsSched, "Sched")
        dsTrainObj.Tables("TrainObj").Rows(oTrainObj.GSel1.DataGrid.CurrentRowIndex).AcceptChanges()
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
        'Dim cm As CurrencyManager = DirectCast(.BindingContext(.Gsel1.DataGrid.DataSource, .Gsel1.DataGrid.DataMember), CurrencyManager)
        'cm.Refresh()
        oTrainObj.GSel1.DataGrid.Refresh()
        oTrainObj.Refresh()
        SetupProgressRadios()
        SeeRightFields()
    End Sub

    Friend Sub ActionOn_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)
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

        oTrainObj.Visible = False
    End Sub
    Private Sub enabler(ByVal param As Boolean)
        With oTrainObj
            '.Gsel2.DataGrid.ReadOnly = True
            '.Gsel2.DataGrid.AllowNavigation = True
            '.Gsel2.DataGrid.Enabled = True
            .GSel1.DataGrid.ReadOnly = Not param
            .GSel1.DataGrid.AllowNavigation = Not param
            .GSel1.DataGrid.Enabled = Not param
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
        End With 'oTrainObj
    End Sub
    Private Sub cyclerefresh()
        With oTrainObj
            If .pf1_p3_Combo1.Text = "Day" Or .pf1_p3_Combo1.Text = "Days" Then
                dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(18) = .pf1_p3_Spinner1.Value 'thisform.gsel1.dataray[thisform.gsel1.list.listindex,19]=.spinner1.value
                dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(17) = 0 'thisform.gsel1.dataray[thisform.gsel1.list.listindex,18]=0
            Else
                dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(17) = .pf1_p3_Spinner1.Value 'Text 'thisform.gsel1.dataray[thisform.gsel1.list.listindex,18]=.spinner1.value
                dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(18) = 0 'thisform.gsel1.dataray[thisform.gsel1.list.listindex,19]=0
            End If
        End With 'oTrainObj
    End Sub
    Private Sub cycleme()
        With oTrainObj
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
            ElseIf dsTrainObj.Tables("TrainObj").Rows.Count = 0 Or .GSel1.DataGrid.CurrentRowIndex < 0 Then 'thisform.gsel1.rowcount==0 .or. thisform.gsel1.list.listindex==0
                .pf1_p3_Combo1.Text = ""
                ReDim MonDays(3)
                MonDays(0) = "Month"
                MonDays(1) = "Months"
                MonDays(2) = "Day"
                MonDays(3) = "Days"
                .pf1_p3_Combo1.DataSource = MonDays
                .pf1_p3_Spinner1.Value = 0
            ElseIf dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(18) < 0 _
            And dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(17) > 0 Then
                'elseif thisform.gsel1.dataray[thisform.gsel1.list.listindex,19]==0 and  thisform.gsel1.dataray[thisform.gsel1.list.listindex,18]>0
                ReDim MonDays(1)
                If dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(18) = 1 Then 'thisform.gsel1.dataray[thisform.gsel1.list.listindex,18]==1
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
                .pf1_p3_Spinner1.Value = dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(17) 'thisform.gsel1.dataray[thisform.gsel1.list.listindex,18]
            ElseIf dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(17) < 0 And dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(18) > 0 Then
                'elseif thisform.gsel1.dataray[thisform.gsel1.list.listindex,18]==0 and  thisform.gsel1.dataray[thisform.gsel1.list.listindex,19]>0
                ReDim MonDays(1)
                If dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(18) = 1 Then 'thisform.gsel1.dataray[thisform.gsel1.list.listindex,19]==1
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
                .pf1_p3_Spinner1.Value = dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(18) 'thisform.gsel1.dataray[thisform.gsel1.list.listindex,19]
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
        End With 'oTrainObj


    End Sub
    Private Sub SchedResp()
        Dim z As Integer
        With oTrainObj
            If dsSched.Tables("Sched").Rows.Count > 0 Then
                Dim stafdex As Integer = -1
                Dim StaffRow As DataRow
                Dim StaffFound As Boolean = False
                For Each StaffRow In AllStaffTable.Rows
                    stafdex = stafdex + 1
                    If StaffRow("StaffKey") = dsSched.Tables("Sched").Rows(.GSel2.DataGrid.CurrentRowIndex)(27) Then
                        StaffFound = True
                        Exit For
                    End If
                Next
                If StaffFound And stafdex > 0 Then
                    .pf1_p4_resp_Combo.SelectedIndex = stafdex
                Else
                    .pf1_p4_resp_Combo.SelectedIndex = -1
                End If
            End If
        End With 'oTrainObj

    End Sub
    Private Sub respandgoal()
        With oTrainObj
            If dsTrainObj.Tables("TrainObj").Rows.Count > 0 Then '.rowcount>0 and  .list.listindex>0

                '*--< Get responsible staff member from staff array via key
                Dim stafdex As Integer = -1
                Dim StaffRow As DataRow
                Dim StaffFound As Boolean = False
                For Each StaffRow In AllStaffTable.Rows
                    'For z = 0 To allStaff.GetUpperBound(0)
                    'If allStaff(z, 1) = dsTrainObj.Tables("TrainObj").Rows(.Gsel1.DataGrid.CurrentRowIndex)(28) Then
                    stafdex = stafdex + 1
                    If StaffRow("StaffKey") = dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(28) Then
                        StaffFound = True
                        Exit For
                    End If
                Next
                'With thisform.pageframe1.page3
                If StaffFound And stafdex > 0 Then
                    'stafrow = asubs(allStaff, stafdex, 1)
                    .pf1_p3_Combo2.SelectedIndex = stafdex
                Else
                    .pf1_p3_Combo2.SelectedIndex = -1
                End If '&& stafdex>0
            End If
        End With 'oTrainObj

    End Sub
    Private Sub SetupProgressRadios()
        With oTrainObj
            If dsTrainObj.Tables("TrainObj").Rows.Count > 0 Then
                If dsTrainObj.Tables("TrainObj").Rows(Math.Max(0, .GSel1.DataGrid.CurrentRowIndex))(8) = 1 Then
                    .pf1_p2_og1_Option1.Checked = True
                ElseIf dsTrainObj.Tables("TrainObj").Rows(Math.Max(0, .GSel1.DataGrid.CurrentRowIndex))(8) = 2 Then
                    .pf1_p2_og1_Option2.Checked = True
                End If
                If dsTrainObj.Tables("TrainObj").Rows(Math.Max(0, .GSel1.DataGrid.CurrentRowIndex))(14) = 1 Then
                    .pf1_p2_og2_Option1.Checked = True
                ElseIf dsTrainObj.Tables("TrainObj").Rows(Math.Max(0, .GSel1.DataGrid.CurrentRowIndex))(14) = 2 Then
                    .pf1_p2_og2_Option2.Checked = True
                End If
                If dsTrainObj.Tables("TrainObj").Rows(Math.Max(0, .GSel1.DataGrid.CurrentRowIndex))(13) = 1 Then
                    .pf1_p2_og3_Option1.Checked = True
                ElseIf dsTrainObj.Tables("TrainObj").Rows(Math.Max(0, .GSel1.DataGrid.CurrentRowIndex))(13) = 2 Then
                    .pf1_p2_og3_Option2.Checked = True
                ElseIf dsTrainObj.Tables("TrainObj").Rows(Math.Max(0, .GSel1.DataGrid.CurrentRowIndex))(13) = 3 Then
                    .pf1_p2_og3_Option3.Checked = True
                End If
                If dsTrainObj.Tables("TrainObj").Rows(Math.Max(0, .GSel1.DataGrid.CurrentRowIndex))(10) = 1 Then
                    .pf1_p2_og4_Option1.Checked = True
                ElseIf dsTrainObj.Tables("TrainObj").Rows(Math.Max(0, .GSel1.DataGrid.CurrentRowIndex))(10) = 0 Then
                    .pf1_p2_og4_Option2.Checked = True
                End If
            End If
        End With 'oTrainObj
    End Sub
    Private Sub SeeRightFields()
        With oTrainObj
            If dsTrainObj.Tables("TrainObj").Rows.Count > 0 Then
                If TabCount > 1 Then
                    .Edit1.Enabled = False
                    .Edit1.Visible = False
                    .TabControl2.Visible = True
                    .TabControl2.Enabled = True
                Else
                    .Edit1.Enabled = True
                    .Edit1.Visible = True
                    .TabControl2.Visible = False
                    .TabControl2.Enabled = False
                End If
                If dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(8) = 1 Then 'thisform.gsel1.dataray[max(1,thisform.gsel1.list.listindex),9]=1 then '&&and  thisform.gsel1.dataray[max(1,thisform.gsel1.list.listindex),11]=false
                    '.edit1.controlsource = "thisform.gsel1.dataray[max(1,thisform.gsel1.list.listindex),12]"
                    .pf1_p2_Edit1.DataBindings.Clear()
                    .pf1_p2_Edit1.DataBindings.Add("Text", dsTrainObj, "TrainObj.taskanal") '	11.	taskanal,
                    .pf1_p3_Check2.Text = "Specify Target Count"
                    .pf1_p3_Label5.Text = "Count"
                ElseIf dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(13) = 2 Or dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(13) = 3 Then 'thisform.gsel1.dataray[max(1,thisform.gsel1.list.listindex),14]=2 .or. thisform.gsel1.dataray[max(1,thisform.gsel1.list.listindex),14]=3 then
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
                If dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(10) = 1 Then 'thisform.gsel1.dataray[max(1,thisform.gsel1.list.listindex),11]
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
                    If Not dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(30).trim = "" Then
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
                If .TabControl1.SelectedTab.Name.Trim Is "TabPage1" Then '.activepage = 1 Then
                    .pf1_p1_Text3.Focus()
                ElseIf .TabControl1.SelectedTab.Name.Trim Is "TabPage2" Then '.activepage = 2 Then
                    If .pf1_p2_og1_Option2.Checked Then
                        .pf1_p2_og1_Option2.Focus()
                    Else
                        .pf1_p2_og1_Option1.Focus()
                    End If
                ElseIf .TabControl1.SelectedTab.Name.Trim Is "TabPage3" Then '.activepage = 3
                    .pf1_p3_Spinner1.Focus() '.page3.spinner1.setfocus()
                ElseIf .TabControl1.SelectedTab.Name.Trim Is "TabPage4" Then '.activepage = 4
                    .GSel2.DataGrid.Focus() '.page4.gsel7.list.setfocus()
                End If
            End If
        End With 'oTrainObj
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
            '.SuspendLayout()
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
            '.ResumeLayout()
        End If
        dsTabs.Clear()
        dsTabs.Dispose()
        dsTabs = Nothing
        daTabs.Dispose()
        daTabs = Nothing
        dropconn(TabConnection)

        With oTrainObj
            If TabCount > 0 Then
                'Dim LabelCount As Integer
                'LabelCount = aTabLabels.GetUpperBound(0)
                If TabCount >= 1 Then
                    .TabPage5.Text = aTabLabels(0, 0)
                Else
                    .TabPage5.Text = "Unused"
                    .TabPage5.Visible = False
                    .TabControl2.Controls.Remove(.TabPage5)
                End If
                If TabCount >= 2 Then
                    .TabPage6.Text = aTabLabels(0, 1)
                Else
                    .TabPage6.Text = "Unused"
                    .TabPage6.Visible = False
                    .TabControl2.Controls.Remove(.TabPage6)
                End If
                If TabCount >= 3 Then
                    .TabPage7.Text = aTabLabels(0, 2)
                Else
                    .TabPage7.Text = "Unused"
                    .TabPage7.Visible = False
                    .TabControl2.Controls.Remove(.TabPage7)
                End If
                If TabCount >= 4 Then
                    .TabPage8.Text = aTabLabels(0, 3)
                Else
                    .TabPage8.Text = "Unused"
                    .TabPage8.Visible = False
                    .TabControl2.Controls.Remove(.TabPage8)
                End If
                If TabCount >= 5 Then
                    .TabPage9.Text = aTabLabels(0, 4)
                Else
                    .TabPage9.Text = "Unused"
                    .TabPage9.Visible = False
                    .TabControl2.Controls.Remove(.TabPage9)
                End If
                If TabCount >= 6 Then
                    .TabPage10.Text = aTabLabels(0, 5)
                Else
                    .TabPage10.Text = "Unused"
                    .TabPage10.Visible = False
                    .TabControl2.Controls.Remove(.TabPage10)
                End If
                If TabCount >= 7 Then
                    .TabPage11.Text = aTabLabels(0, 6)
                Else
                    .TabPage11.Text = "Unused"
                    .TabPage11.Visible = False
                    .TabControl2.Controls.Remove(.TabPage11)
                End If
                If TabCount >= 8 Then
                    .TabPage12.Text = aTabLabels(0, 7)
                Else
                    .TabPage12.Text = "Unused"
                    .TabPage12.Visible = False
                    .TabControl2.Controls.Remove(.TabPage12)
                End If
            End If
        End With 'oTrainObj
    End Sub
    Private Sub StartTrainObjTransaction()
        GetTrainObjConnection()
        TrainObjTrans = TrainObjConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        TrainObjCmd.Transaction = TrainObjTrans
        TrainObjTransCommitted = False
    End Sub
    Private Sub LoadTrainObjData()
        If TrainObjTransCommitted Then
            StartTrainObjTransaction()
        End If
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
    Private Sub StartSchedTransaction()
        GetScheduleConnection()
        SchedTrans = SchedConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        SchedCmd.Transaction = SchedTrans
        SchedTransCommitted = False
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
            StartSchedTransaction()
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
                oTrainObj.TabPage4.Enabled = True
            End If
        Else
            oTrainObj.TabPage4.Enabled = False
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
        'If .TabPage4.Visible And Not dsSched.Tables("Sched").Rows.Count = 0 Then
        '    'allstaffrow = 0
        '    'allstaffelem=ascan(allstaff,thisform.pageframe1.page4.gsel7.dataray[max(1,thisform.pageframe1.page4.gsel7.list.listindex),28])
        '    'If allstaffelem > 0 Then
        '    '    allstaffrow = asubscript(allStaff, allstaffelem, 1)
        '    'End If
        '    'thisform.pageframe1.page4.resp_combo.listindex = allstaffrow
        '    Dim z As Integer
        '    For z = 0 To allStaff.GetUpperBound(0)
        '        If dsSched.Tables("Sched").Rows(.Gsel2.DataGrid.CurrentRowIndex)(27) = allStaff(z, 1) Then ' allstaffelem=ascan(allstaff,thisform.pageframe1.page4.gsel7.dataray[max(1,thisform.pageframe1.page4.gsel7.list.listindex),28])
        '            .pf1_p4_resp_Combo.SelectedIndex = z
        '            Exit For
        '        End If
        '    Next
        'End If
        If dsSched.Tables("Sched").Rows.Count = 0 Then
            With oTrainObj
                .pf1_p4_Spinner1.Value = 0
                .pf1_p4_Spinner2.Value = 0
                .pf1_p4_mon_CheckBox1.CheckState = CheckState.Unchecked
                .pf1_p4_tues_CheckBox2.CheckState = CheckState.Unchecked
                .pf1_p4_wed_CheckBox3.CheckState = CheckState.Unchecked
                .pf1_p4_thur_checkbox4.CheckState = CheckState.Unchecked
                .pf1_p4_fri_CheckBox5.CheckState = CheckState.Unchecked
                .pf1_p4_sat_CheckBox6.CheckState = CheckState.Unchecked
                .pf1_p4_sun_CheckBox7.CheckState = CheckState.Unchecked
                .pf1_p4_rmon_CheckBox8.CheckState = CheckState.Unchecked
                .pf1_p4_rtues_CheckBox9.CheckState = CheckState.Unchecked
                .pf1_p4_rwed_CheckBox10.CheckState = CheckState.Unchecked
                .pf1_p4_rthur_CheckBox11.CheckState = CheckState.Unchecked
                .pf1_p4_rfri_CheckBox12.CheckState = CheckState.Unchecked
                .pf1_p4_rsat_CheckBox13.CheckState = CheckState.Unchecked
                .pf1_p4_rsun_CheckBox14.CheckState = CheckState.Unchecked
            End With 'oTrainObj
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
    Private Sub PerformLogicBindings()
        With oTrainObj
            AddHandler .btnOK.Click, AddressOf ActionOn_Ok_Click
            AddHandler .btnApply.Click, AddressOf ActionOn_Apply_Click
            AddHandler .btnCancel.Click, AddressOf ActionOn_Cancel_Click
            AddHandler .pf1_p1_Text5.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .pf1_p1_Text6.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .pf1_p1_Text5.Validating, AddressOf ActionOn_pf1_p1_Text5_Validating
            AddHandler .pf1_p1_Text6.Validating, AddressOf ActionOn_pf1_p1_Text6_Validating
            AddHandler .GSel1.DataGrid.CurrentCellChanged, AddressOf ActionOn_Gsel1_DataGrid_CurrentCellChanged
            AddHandler .pf1_p2_og1_Option1.CheckedChanged, AddressOf ActionOn_pf1_p2_og1_Option1_CheckedChanged
            AddHandler .pf1_p2_og1_Option2.CheckedChanged, AddressOf ActionOn_pf1_p2_og1_Option2_CheckedChanged
            AddHandler .pf1_p2_og2_Option1.CheckedChanged, AddressOf ActionOn_pf1_p2_og2_Option1_CheckedChanged
            AddHandler .pf1_p2_og2_Option2.CheckedChanged, AddressOf ActionOn_pf1_p2_og2_Option2_CheckedChanged
            AddHandler .pf1_p2_og4_Option1.CheckedChanged, AddressOf ActionOn_pf1_p2_og4_Option1_CheckedChanged
            AddHandler .pf1_p2_og4_Option2.CheckedChanged, AddressOf ActionOn_pf1_p2_og4_Option2_CheckedChanged
            AddHandler .pf1_p2_og3_Option1.CheckedChanged, AddressOf ActionOn_pf1_p2_og3_Option1_CheckedChanged
            AddHandler .pf1_p2_og3_Option2.CheckedChanged, AddressOf ActionOn_pf1_p2_og3_Option2_CheckedChanged
            AddHandler .pf1_p2_og3_Option3.CheckedChanged, AddressOf ActionOn_pf1_p2_og3_Option3_CheckedChanged
            AddHandler .GSel1.gInsert.Click, AddressOf ActionOn_Gsel1_Insert_Click
            AddHandler .GSel1.gOK.Click, AddressOf ActionOn_Gsel1_OK_Click
            AddHandler .GSel1.gCancel.Click, AddressOf ActionOn_Gsel1_Cancel_Click
            AddHandler .GSel1.gEdit.Click, AddressOf ActionOn_Gsel1_Edit_Click
            AddHandler .GSel1.gDelete.Click, AddressOf ActionOn_Gsel1_Delete_Click
            AddHandler .GSel2.DataGrid.CurrentCellChanged, AddressOf ActionOn_Gsel2_DataGrid_CurrentCellChanged
            AddHandler .GSel2.gInsert.Click, AddressOf ActionOn_Gsel2_Insert_Click
            AddHandler .GSel2.gEdit.Click, AddressOf ActionOn_Gsel2_Edit_Click
            AddHandler .GSel2.gDelete.Click, AddressOf ActionOn_Gsel2_Delete_Click
            AddHandler .GSel2.gOK.Click, AddressOf ActionOn_Gsel2_OK_Click
            AddHandler .GSel2.gCancel.Click, AddressOf ActionOn_Gsel2_Cancel_Click
            AddHandler .pf1_p3_Check1.CheckedChanged, AddressOf ActionOn_pf1_p3_Check1_CheckedChanged
            AddHandler .pf1_p3_Text5.Validating, AddressOf ActionOn_pf1_p3_Text5_Validating
            AddHandler .pf1_p3_Text5.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .pf1_p3_Combo2.SelectedIndexChanged, AddressOf ActionOn_pf1_p3_Combo2_SelectedIndexChanged
            AddHandler .pf1_p3_Combo2.GotFocus, AddressOf ActionOn_pf1_p3_Combo2_GotFocus
            AddHandler .pf1_p3_Combo2.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .pf1_p3_Combo3.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .pf1_p3_Combo3.SelectedIndexChanged, AddressOf ActionOn_pf1_p3_Combo3_SelectedIndexChanged
            AddHandler .pf1_p4_time_Text.ValueChanged, AddressOf ActionOn_pf1_p4_time_Text_ValueChanged
            AddHandler .pf1_p4_tues_CheckBox2.CheckedChanged, AddressOf ActionOn_pf1_p4_tues_CheckBox2_CheckedChanged
            AddHandler .pf1_p4_mon_CheckBox1.CheckedChanged, AddressOf ActionOn_pf1_p4_mon_CheckBox1_CheckedChanged
            AddHandler .pf1_p4_wed_CheckBox3.CheckedChanged, AddressOf ActionOn_pf1_p4_wed_CheckBox3_CheckedChanged
            AddHandler .pf1_p4_thur_checkbox4.CheckedChanged, AddressOf ActionOn_pf1_p4_thur_checkbox4_CheckedChanged
            AddHandler .pf1_p4_fri_CheckBox5.CheckedChanged, AddressOf ActionOn_pf1_p4_fri_CheckBox5_CheckedChanged
            AddHandler .pf1_p4_sat_CheckBox6.CheckedChanged, AddressOf ActionOn_pf1_p4_sat_CheckBox6_CheckedChanged
            AddHandler .pf1_p4_sun_CheckBox7.CheckedChanged, AddressOf ActionOn_pf1_p4_sun_CheckBox7_CheckedChanged
            AddHandler .pf1_p4_rmon_CheckBox8.CheckedChanged, AddressOf ActionOn_pf1_p4_rmon_CheckBox8_CheckedChanged
            AddHandler .pf1_p4_rtues_CheckBox9.CheckedChanged, AddressOf ActionOn_pf1_p4_rtues_CheckBox9_CheckedChanged
            AddHandler .pf1_p4_rwed_CheckBox10.CheckedChanged, AddressOf ActionOn_pf1_p4_rwed_CheckBox10_CheckedChanged
            AddHandler .pf1_p4_rthur_CheckBox11.CheckedChanged, AddressOf ActionOn_pf1_p4_rthur_CheckBox11_CheckedChanged
            AddHandler .pf1_p4_rfri_CheckBox12.CheckedChanged, AddressOf ActionOn_pf1_p4_rfri_CheckBox12_CheckedChanged
            AddHandler .pf1_p4_rsat_CheckBox13.CheckedChanged, AddressOf ActionOn_pf1_p4_rsat_CheckBox13_CheckedChanged
            AddHandler .pf1_p4_rsun_CheckBox14.CheckedChanged, AddressOf ActionOn_pf1_p4_rsun_CheckBox14_CheckedChanged
            AddHandler .pf1_p4_objno_Combo.SelectedIndexChanged, AddressOf ActionOn_pf1_p4_objno_Combo_SelectedIndexChanged
            AddHandler .pf1_p4_resp_Combo.SelectedIndexChanged, AddressOf ActionOn_pf1_p4_resp_Combo_SelectedIndexChanged
            AddHandler .pf1_p4_Spinner1.Validating, AddressOf ActionOn_pf1_p4_Spinner1_Validating
            AddHandler .pf1_p4_Spinner2.Validating, AddressOf ActionOn_pf1_p4_Spinner2_Validating
            AddHandler .pf1_p1_Text3.GotFocus, AddressOf ActionOn_pf1_p1_Text3_GotFocus
            AddHandler .pf1_p1_Text4.GotFocus, AddressOf ActionOn_pf1_p1_Text4_GotFocus
            AddHandler .pf1_p1_Text1.GotFocus, AddressOf ActionOn_pf1_p1_Text1_GotFocus
            AddHandler .Edit1.GotFocus, AddressOf ActionOn_Edit1_GotFocus
            AddHandler .pf2_p1_Edit1.GotFocus, AddressOf ActionOn_pf2_p1_Edit1_GotFocus
            AddHandler .pf2_p2_Edit1.GotFocus, AddressOf ActionOn_pf2_p2_Edit1_GotFocus
            AddHandler .pf2_p3_Edit1.GotFocus, AddressOf ActionOn_pf2_p3_Edit1_GotFocus
            AddHandler .pf2_p4_Edit1.GotFocus, AddressOf ActionOn_pf2_p4_Edit1_GotFocus
            AddHandler .pf2_p5_Edit1.GotFocus, AddressOf ActionOn_pf2_p1_Edit5_GotFocus
            AddHandler .pf2_p6_Edit1.GotFocus, AddressOf ActionOn_pf2_p6_Edit1_GotFocus
            AddHandler .pf1_p2_Text1.GotFocus, AddressOf ActionOn_pf1_p2_Text1_GotFocus
            AddHandler .pf1_p2_Edit1.GotFocus, AddressOf ActionOn_pf1_p2_Edit1_GotFocus
            AddHandler .pf1_p2_Edit1.LostFocus, AddressOf ActionOn_pf1_p2_Edit1_LostFocus
            AddHandler .pf1_p2_Edit2.GotFocus, AddressOf ActionOn_pf1_p2_Edit2_GotFocus
            AddHandler .pf1_p2_Edit2.LostFocus, AddressOf ActionOn_pf1_p2_Edit2_LostFocus
            AddHandler .pf1_p3_Edit1.GotFocus, AddressOf ActionOn_pf1_p3_Edit1_GotFocus
            AddHandler .pf1_p4_progtitle_Text.GotFocus, AddressOf ActionOn_pf1_p4_progtitle_Text_GotFocus
            AddHandler .GSel1.DataGrid.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gInsert.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gEdit.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gDelete.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gOptions.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gCustom.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gOK.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gCancel.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.DataGrid.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gInsert.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gEdit.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gDelete.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gOK.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gCancel.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .pf1_p1_Combo2.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .pf1_p2_og1_Option1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .pf1_p2_og1_Option2.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .pf1_p2_og4_Option2.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .pf1_p2_og4_Option1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .pf1_p2_og3_Option1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .pf1_p2_og3_Option2.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .pf1_p2_og3_Option3.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .pf1_p2_og2_Option1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .pf1_p2_og2_Option2.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .pf1_p3_Spinner1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .pf1_p3_Combo1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .pf1_p3_Text1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .pf1_p3_Text2.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .pf1_p3_Text3.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .pf1_p3_Text6.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .pf1_p3_Check1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .pf1_p3_Check4.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .pf1_p3_Check3.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .pf1_p3_Text4.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .pf1_p3_Check2.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .pf1_p3_Pickfly1.GotFocus, AddressOf ActionDisableSpellChkr

        End With 'oTrainObj
    End Sub


    Friend Sub ActionDisableSpellChkr(ByVal sender As Object, ByVal e As System.EventArgs)

        oTrainObj.btnSpellChkr.Enabled = False

    End Sub 'ActionDisableSpellChkr

    Friend Sub ActionOn_pf1_p1_Text5_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs) 'Handles pf1_p1_Text5.Validating
        If Not inload Then
            With oTrainObj
                If Not .GSel1.gInsert.Visible Then
                    If Val(.pf1_p1_Text5.Text.ToString.Trim) > Val(.pf1_p1_Text6.Text.ToString.Trim) Then
                        .pf1_p1_Text6.Text = .pf1_p1_Text5.Text
                        .pf1_p1_Text6.Refresh()
                    End If
                    If Val(.pf1_p1_Text5.Text.ToString.Trim) <= Val(.pf1_p1_Text6.Text.ToString.Trim) Or 0 = Val(.pf1_p1_Text6.Text.ToString.Trim) Then
                        e.Cancel = False
                    Else
                        MsgBox("This value must be less than or equal to the value in the next field", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                        e.Cancel = True
                    End If
                End If
            End With 'oTrainObj
        End If
    End Sub

    Friend Sub ActionOn_pf1_p1_Text6_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs) 'Handles pf1_p1_Text6.Validating
        If Not inload Then
            With oTrainObj
                If Not .GSel1.gInsert.Visible Then
                    If Val(.pf1_p1_Text6.Text.ToString.Trim) < Val(.pf1_p1_Text5.Text.ToString.Trim) Then
                        MsgBox("This value must be greater than or equal to the value in the previous field.  Adjusting previous field", MsgBoxStyle.Information + MsgBoxStyle.OkOnly)
                        .pf1_p1_Text5.Text = Val(.pf1_p1_Text6.Text.ToString.Trim)
                        .pf1_p1_Text5.Refresh()
                        e.Cancel = False
                    Else
                        e.Cancel = True
                    End If
                End If
            End With 'oTrainObj
        End If
    End Sub
    Friend Sub ActionOn_Gsel1_DataGrid_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs)
        If Not inload Then
            oTrainObj.BindingContext(dsSched.Tables("Sched")).EndCurrentEdit()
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

    Friend Sub ActionOn_pf1_p2_og1_Option1_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)
        'If g1Insert.Text = "OK" Then
        With oTrainObj
            If .pf1_p2_og1_Option1.Checked Then
                dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(8) = 1
            ElseIf .pf1_p2_og1_Option2.Checked Then
                dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(8) = 2
            End If
            If .pf1_p2_og2_Option2.Checked And .pf1_p2_og3_Option1.Checked Then
                dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(32) = True
            Else
                dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(32) = False
            End If
        End With 'oTrainObj
        SeeRightFields()
    End Sub
    Friend Sub ActionOn_pf1_p2_og1_Option2_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)
        'If g1Insert.Text = "OK" Then
        With oTrainObj
            If .pf1_p2_og1_Option1.Checked Then
                dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(8) = 1
            ElseIf .pf1_p2_og1_Option2.Checked Then
                dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(8) = 2
            End If
            If .pf1_p2_og2_Option2.Checked And .pf1_p2_og3_Option1.Checked Then
                dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(32) = True
            Else
                dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(32) = False
            End If
        End With
        SeeRightFields()
    End Sub
    'If dsTrainObj.Tables("TrainObj").Rows(.Gsel1.DataGrid.CurrentRowIndex)(14) = 1 Then
    '    .pf1_p2_og2_Option1.Checked = True
    'ElseIf dsTrainObj.Tables("TrainObj").Rows(.Gsel1.DataGrid.CurrentRowIndex)(14) = 2 Then
    '    .pf1_p2_og2_Option2.Checked = True
    'End If
    'If dsTrainObj.Tables("TrainObj").Rows(.Gsel1.DataGrid.CurrentRowIndex)(13) = 1 Then
    '    .pf1_p2_og3_Option1.Checked = True
    'ElseIf dsTrainObj.Tables("TrainObj").Rows(.Gsel1.DataGrid.CurrentRowIndex)(13) = 2 Then
    '    .pf1_p2_og3_Option2.Checked = True
    'ElseIf dsTrainObj.Tables("TrainObj").Rows(.Gsel1.DataGrid.CurrentRowIndex)(13) = 3 Then
    '    .pf1_p2_og3_Option3.Checked = True
    'End If

    Friend Sub ActionOn_pf1_p2_og2_Option1_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)
        With oTrainObj
            If .pf1_p2_og2_Option1.Checked Then
                dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(14) = 1
            ElseIf .pf1_p2_og2_Option2.Checked Then
                dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(14) = 2
            End If
        End With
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
    Friend Sub ActionOn_pf1_p2_og2_Option2_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)
        With oTrainObj
            If .pf1_p2_og2_Option1.Checked Then
                dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(14) = 1
            ElseIf .pf1_p2_og2_Option2.Checked Then
                dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(14) = 2
            End If
        End With 'oTrainObj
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

    Friend Sub ActionOn_pf1_p2_og4_Option1_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)
        With oTrainObj
            If .pf1_p2_og4_Option1.Checked Then
                dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(10) = 1
            ElseIf .pf1_p2_og4_Option2.Checked Then
                dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(10) = 0
            End If
        End With 'oTrainObj
        SeeRightFields()
    End Sub
    Friend Sub ActionOn_pf1_p2_og4_Option2_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)
        With oTrainObj
            If .pf1_p2_og4_Option1.Checked Then
                dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(10) = 1
            ElseIf .pf1_p2_og4_Option2.Checked Then
                dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(10) = 0
            End If
        End With 'oTrainObj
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

    Friend Sub ActionOn_pf1_p2_og3_Option1_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)
        With oTrainObj
            If .pf1_p2_og3_Option1.Checked Then
                dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(13) = 1
            ElseIf .pf1_p2_og3_Option2.Checked Then
                dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(13) = 2
            ElseIf .pf1_p2_og3_Option3.Checked Then
                dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(13) = 3
            End If
        End With 'oTrainObj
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
    Friend Sub ActionOn_pf1_p2_og3_Option2_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)
        With oTrainObj
            If .pf1_p2_og3_Option1.Checked Then
                dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(13) = 1
            ElseIf .pf1_p2_og3_Option2.Checked Then
                dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(13) = 2
            ElseIf .pf1_p2_og3_Option3.Checked Then
                dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(13) = 3
            End If
        End With 'oTrainObj
        SeeRightFields()
    End Sub
    Friend Sub ActionOn_pf1_p2_og3_Option3_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)
        With oTrainObj
            If .pf1_p2_og3_Option1.Checked Then
                dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(13) = 1
            ElseIf .pf1_p2_og3_Option2.Checked Then
                dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(13) = 2
            ElseIf .pf1_p2_og3_Option3.Checked Then
                dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(13) = 3
            End If
        End With 'oTrainObj
        SeeRightFields()
    End Sub
    Friend Sub ActionOn_Gsel1_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)
        Dim NewRowDex As Integer
        With oTrainObj
            inedit = 0
            .GSel1.DataGrid.ReadOnly = False
            .GSel1.DataGrid.AllowNavigation = True
            .GSel1.DataGrid.Enabled = True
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
                .GSel1.DataGrid.CurrentRowIndex = .BindingContext(dsTrainObj.Tables("TrainObj")).Count - 1
                .GSel1.DataGrid.Refresh()
                .Refresh()
                'dsTrainObj.Tables("TrainObj").Rows(.Gsel1.DataGrid.CurrentRowIndex)(52) = GetaKey("TrainObj")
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
            .GSel1.DataGrid.ReadOnly = False
            .GSel1.DataGrid.AllowNavigation = False
            .GSel1.DataGrid.Enabled = True
            .GSel1.gDelete.Enabled = False
            .GSel1.gDelete.Visible = False
            .GSel1.gEdit.Visible = False
            .GSel1.gInsert.Visible = False
            .GSel1.gCustom.Visible = False
            '.GSel1.gDone.Visible = False
            .GSel1.gOptions.Visible = False
            .GSel1.gOK.Visible = True
            .GSel1.gCancel.Visible = True
            '.Gsel1.DataGrid.Item(NewRowDex, 0).focus()
            ''// get a point to click

            'Dim rect As Rectangle = .Gsel1.DataGrid.GetCellBounds(NewRowDex, 1)
            'Dim lparam As Int32 = ((rect.Left - 4) * 65536) + rect.Top + 4

            ''// click it

            'SendMessage(Handle, WM_LBUTTONDOWN, 0, lparam)
            'SendMessage(Handle, WM_LBUTTONUP, 0, lparam)

            .GSel1.DataGrid.Select(NewRowDex)
            .GSel1.DataGrid.Focus()
        End With 'oTrainObj
    End Sub
    Shared Function SendMessage(ByVal hWnd As IntPtr, ByVal msg As Int32, _
        ByVal wParam As Int32, ByVal lParam As Int32) As Boolean
    End Function

    Friend Sub ActionOn_Gsel1_OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) 'Handles g1OK.Click
        With oTrainObj
            If "" <> dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(0).trim And "" <> dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(1).trim Then
                dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex).EndEdit()
                Try
                    daTrainObj.Update(dsTrainObj.Tables("TrainObj"))
                Catch ex As Exception
                    MsgBox("Unable to save changes - " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                End Try

                enabler(False)
                inedit = 1
                .GSel1.gDelete.Enabled = permitted("Objectiv", "Delete")
                .GSel1.gDelete.Visible = True
                .GSel1.gEdit.Visible = True
                .GSel1.gInsert.Visible = True
                '.GSel1.gDone.Visible = False
                .GSel1.gOptions.Visible = False
                .GSel1.gOK.Visible = False
                .GSel1.gCancel.Visible = False
                If past Then
                    If .GSel1.gDelete.Enabled Then
                        .GSel1.gCustom.Visible = True
                    Else
                        .GSel1.gCustom.Visible = False
                    End If
                End If
            Else
                Dim usersaid As MsgBoxResult
                usersaid = MsgBox("The Objective number and Title fields must be filled out" + Chr(13) + "in order to insert this record into the database." + Chr(13) + "Click OK to try again." + Chr(13) + "Click Cancel to abandon.", MsgBoxStyle.Exclamation + MsgBoxStyle.OkCancel)
                If usersaid = vbCancel Then
                    ActionOn_Gsel1_Cancel_Click(sender, e)
                End If
            End If
        End With 'oTrainObj
    End Sub

    Friend Sub ActionOn_Gsel1_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) 'Handles g1Cancel.Click
        With oTrainObj
            .BindingContext(dsTrainObj.Tables("TrainObj")).CancelCurrentEdit()
            If inedit Then
                dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex).CancelEdit()
                dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex).RejectChanges()
            Else
                .BindingContext(dsTrainObj.Tables("TrainObj")).RemoveAt(.GSel1.DataGrid.CurrentRowIndex)
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel1.DataGrid.DataSource, .GSel1.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel1.DataGrid.Refresh()
            enabler(False)
            inedit = 0
            .GSel1.gDelete.Enabled = permitted("Objectiv", "Delete")
            .GSel1.gDelete.Visible = True
            .GSel1.gEdit.Visible = True
            .GSel1.gInsert.Visible = True
            '.GSel1.gDone.Visible = False
            .GSel1.gOptions.Visible = False
            .GSel1.gOK.Visible = False
            .GSel1.gCancel.Visible = False
            If past Then
                If .GSel1.gDelete.Enabled Then
                    .GSel1.gCustom.Visible = True
                Else
                    .GSel1.gCustom.Visible = False
                End If
            End If
        End With 'oTrainObj

    End Sub
    Friend Sub ActionOn_Gsel1_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) 'Handles g1Edit.Click
        With oTrainObj
            dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex).BeginEdit()
            enabler(True)
            .GSel1.DataGrid.ReadOnly = False
            .GSel1.DataGrid.AllowNavigation = False
            .GSel1.DataGrid.Enabled = True
            .GSel2.DataGrid.Enabled = False
            inedit = 1
            .GSel1.gDelete.Enabled = permitted("Objectiv", "Delete")
            .GSel1.gDelete.Visible = False
            .GSel1.gEdit.Visible = False
            .GSel1.gInsert.Visible = False
            .GSel1.gCustom.Visible = False
            '.GSel1.gDone.Visible = False
            .GSel1.gOptions.Visible = False
            .GSel1.gOK.Visible = True
            .GSel1.gCancel.Visible = True
        End With 'oTrainObj
    End Sub
    Friend Sub ActionOn_Gsel1_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) 'Handles g1Delete.Click
        With oTrainObj
            If past Then
                .BindingContext(dsTrainObj.Tables("TrainObj")).RemoveAt(.GSel1.DataGrid.CurrentRowIndex)
            Else
                dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(37) = 0
            End If
            dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex).EndEdit()
            daTrainObj.Update(dsTrainObj.Tables("TrainObj"))
        End With 'oTrainObj
    End Sub

    Friend Sub ActionOn_Gsel2_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) 'Handles g2Insert.Click
        inSchededit = 0
        With oTrainObj
            Try
                .BindingContext(dsSched.Tables("Sched")).EndCurrentEdit()
                .BindingContext(dsSched.Tables("Sched")).Position = .BindingContext(dsSched.Tables("Sched")).Count - 1
                .BindingContext(dsSched.Tables("Sched")).AddNew()
                .BindingContext(dsSched.Tables("Sched")).Position = .BindingContext(dsSched.Tables("Sched")).Count - 1
                Dim NewRowDex As Integer = .BindingContext(dsSched.Tables(0)).Position
                dsSched.Tables(0).Rows(NewRowDex)(0) = dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(0) '* 0  objno,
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
                dsSched.Tables(0).Rows(NewRowDex)(27) = dsTrainObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(28) '* 27 resp_key,
                dsSched.Tables(0).Rows(NewRowDex)(28) = dsTrainObj.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(52) '* 28 obj_key,
                dsSched.Tables(0).Rows(NewRowDex)(29) = GetaKey("Schedule") '* 29 sched_key
                .GSel2.DataGrid.Refresh()
                .GSel2.DataGrid.CurrentRowIndex = .BindingContext(dsSched.Tables("Sched")).Count - 1
                .Refresh()
                'dsTrainObj.Tables("Sched").Rows(.Gsel1.DataGrid.CurrentRowIndex)(29) = GetaKey("Schedule")
            Catch ex As Exception

            End Try
            SchedEnabler(True)
            If Not past Then
                'thisform.pageframe1.page4.resp_combo.listindex = thisform.pageframe1.page3.combo2.listindex
                .pf1_p4_resp_Combo.SelectedIndex = .pf1_p3_Combo2.SelectedIndex
            End If
            'this.parent.refreshthis()
            .TabPage1.Enabled = False
            .TabPage2.Enabled = False
            .TabPage3.Enabled = False
            clash_told = False
            .GSel2.gDelete.Enabled = False
            .GSel2.gDelete.Visible = False
            .GSel2.gInsert.Visible = False
            .GSel2.gEdit.Visible = False
            .GSel2.gOK.Visible = True
            .GSel2.gCancel.Visible = True
        End With 'oTrainObj
    End Sub

    Friend Sub ActionOn_Gsel2_OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) 'Handles g2OK.Click
        With oTrainObj
            If "" <> dsSched.Tables("Sched").Rows(.GSel2.DataGrid.CurrentRowIndex)(0).trim And "" <> dsSched.Tables("Sched").Rows(.GSel1.DataGrid.CurrentRowIndex)(1).trim Then
                dsSched.Tables("Sched").Rows(.GSel2.DataGrid.CurrentRowIndex).EndEdit()
                daSched.Update(dsSched.Tables("Sched"))
                .GSel2.gDelete.Visible = True
                .GSel2.gDelete.Enabled = permitted("Schedule", "Delete")
                .GSel2.gInsert.Visible = True
                .GSel2.gEdit.Visible = True
                .GSel2.gOK.Visible = False
                .GSel2.gCancel.Visible = False
                SchedEnabler(False)
                inSchededit = 1
                .TabPage1.Enabled = True
                .TabPage2.Enabled = True
                .TabPage3.Enabled = True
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
                If "" <> .pf1_p4_progtitle_Text.Text.Trim _
                And ((.pf1_p4_mon_CheckBox1.CheckState = CheckState.Checked _
                      Or .pf1_p4_tues_CheckBox2.CheckState = CheckState.Checked _
                      Or .pf1_p4_wed_CheckBox3.CheckState = CheckState.Checked _
                      Or .pf1_p4_thur_checkbox4.CheckState = CheckState.Checked _
                      Or .pf1_p4_fri_CheckBox5.CheckState = CheckState.Checked _
                      Or .pf1_p4_sat_CheckBox6.CheckState = CheckState.Checked _
                      Or .pf1_p4_sun_CheckBox7.CheckState = CheckState.Checked) _
                Or ("" <> .pf1_p4_do_Text.Text.Trim And "" <> .pf1_p4_do_Combo.Text.Trim)) Then
                    'if .dataray[max(.list.listindex,1),2]<>.beforeimage[max(.list.listindex,1),2]
                    '   if dssched.Tables("Sched").Rows(.Gsel2.DataGrid.CurrentRowIndex)(1)<>.beforeimage[max(.list.listindex,1),2]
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
                        ActionOn_Gsel2_Cancel_Click(sender, e)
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
                    ActionOn_Gsel2_Cancel_Click(sender, e)
                End If
            End If
        End With 'oTrainObj
    End Sub
    Friend Sub ActionOn_Gsel2_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) 'Handles g2Delete.Click
        With oTrainObj
            'If past Then
            .BindingContext(dsSched.Tables("Sched")).RemoveAt(.GSel2.DataGrid.CurrentRowIndex)
            'Else
            '    dsSched.Tables("Sched").Rows(.Gsel1.DataGrid.CurrentRowIndex)(37) = 0
            'End If
            dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex).EndEdit()
            daTrainObj.Update(dsTrainObj.Tables("TrainObj"))
        End With 'oTrainObj
    End Sub
    Friend Sub ActionOn_Gsel2_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) 'Handles g2Edit.Click
        With oTrainObj
            dsSched.Tables("Sched").Rows(.GSel2.DataGrid.CurrentRowIndex).BeginEdit()
            SchedEnabler(True)
            .GSel1.DataGrid.Enabled = False
            inSchededit = 1
            .TabPage1.Enabled = True
            .TabPage2.Enabled = True
            .TabPage3.Enabled = True
            .GSel2.gDelete.Enabled = False
            .GSel2.gDelete.Visible = False
            .GSel2.gInsert.Visible = False
            .GSel2.gEdit.Visible = False
            .GSel2.gOK.Visible = True
            .GSel2.gCancel.Visible = True
        End With 'oTrainObj
    End Sub

    Friend Sub ActionOn_Gsel2_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) 'Handles g2Cancel.Click
        With oTrainObj
            .BindingContext(dsSched.Tables("Sched")).CancelCurrentEdit()
            dsSched.Tables("Sched").Rows(.GSel2.DataGrid.CurrentRowIndex).RejectChanges()
            If inSchededit Then
                dsSched.Tables("Sched").Rows(.GSel2.DataGrid.CurrentRowIndex).CancelEdit()
            Else
                .BindingContext(dsSched.Tables("Sched")).RemoveAt(.GSel2.DataGrid.CurrentRowIndex)
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel2.DataGrid.DataSource, .GSel2.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel2.DataGrid.Refresh()
            SchedEnabler(False)
            inSchededit = 0
            .TabPage1.Enabled = False
            .TabPage2.Enabled = False
            .TabPage3.Enabled = False
            clash_told = True
            'if set("MESSAGE",1)="Conflict Resolved"
            '    set Message to
            'End If
            .GSel2.gDelete.Enabled = permitted("Schedule", "Delete")
            .GSel2.gDelete.Visible = True
            .GSel2.gInsert.Visible = True
            .GSel2.gEdit.Visible = True
            .GSel2.gOK.Visible = False
            .GSel2.gCancel.Visible = False
        End With 'oTrainObj

    End Sub
    'Private Sub .TabControl1_SelectedIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs) 'Handles .TabControl1.SelectedIndexChanged

    'If .TabControl1.SelectedTab.Na.Trim Is "TabPage4" Then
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
    '    '.Gsel2.DataGrid.DataBindings.Clear()
    'End If
    'End Sub

    'Private Sub pf1_p3_Spinner1_ValueChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) 'Handles pf1_p3_Spinner1.ValueChanged
    '    cyclerefresh()
    '    cycleme()
    'End Sub

    'Private Sub pf1_p3_Combo1_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) 'Handles pf1_p3_Combo1.SelectedIndexChanged
    '    cyclerefresh()
    '    cycleme()
    'End Sub

    Friend Sub ActionOn_pf1_p3_Check1_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)
        With oTrainObj
            If Not inload Then
                'If this.Value = False And Trim(thisform.pageframe1.page3.combo3.Value) = "Approved" Then
                If .pf1_p3_Check1.CheckState = CheckState.Unchecked And .pf1_p3_Combo3.Text.Trim = "Approved" Then
                    MsgBox("Cannot set priority off when status is Approved", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                    .pf1_p3_Check1.CheckState = CheckState.Checked
                Else
                    'if pf1_p3_Check1.Checked and not trim(thisform.pageframe1.page3.combo3.Value)="Approved" and not ""==trim(thisform.pageframe1.page3.combo3.Value)
                    If .pf1_p3_Check1.CheckState = CheckState.Checked And Not .pf1_p3_Combo3.Text.Trim = "Approved" _
                    And Not "" = .pf1_p3_Combo3.Text.Trim Then
                        MsgBox("Cannot set priority on when status is " & .pf1_p3_Combo3.Text.Trim, MsgBoxStyle.Information + MsgBoxStyle.OkOnly)
                        .pf1_p3_Check1.CheckState = CheckState.Unchecked
                    End If
                End If
            End If
        End With 'oTrainObj
    End Sub

    Friend Sub ActionOn_pf1_p3_Text5_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs)
        Dim retval As Boolean
        With oTrainObj
            If Not inload Then
                If dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(13) = 1 Then 'thisform.gsel1.dataray[thisform.gsel1.list.listindex,14]=1
                    If Val(.pf1_p3_Text5.ToString.Trim) > 100 Or .pf1_p3_Check3.CheckState = CheckState.Checked _
                    And Val(.pf1_p3_Text5.ToString.Trim) <= Val(.pf1_p3_Text4.ToString.Trim) _
                    Or Val(.pf1_p3_Text5.ToString.Trim) < 1 Then
                        MsgBox("Target step may not exceed 100% or be less than the baseline and must be greater than 0.    Unchecking target check box.", MsgBoxStyle.Information + MsgBoxStyle.OkOnly)
                        .pf1_p3_Check2.CheckState = CheckState.Unchecked 'thisform.pageframe1.page3.check2.value=false
                        '.pf1_p3_Check2.Refresh() 'thisform.pageframe1.page3.check2.refresh()
                        retval = True
                    Else
                        retval = True
                    End If
                Else
                    If dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(8) = 1 Then 'thisform.gsel1.dataray[thisform.gsel1.list.listindex,9]=1
                        'If (thisform.pageframe1.page3.check3.value And Val(LTrim(Str(this.value))) <= Val(LTrim(Str(thisform.pageframe1.page3.text4.value)))) 
                        'Or Val(LTrim(Str(this.value))) < 0 Then
                        If (.pf1_p3_Check3.CheckState = CheckState.Checked And Val(.pf1_p3_Text5.ToString.Trim) <= Val(.pf1_p3_Text4.ToString.Trim)) _
                        Or Val(.pf1_p3_Text5.ToString.Trim) < 0 Then
                            MsgBox("Target step may not be less than the baseline and must be greater than 0.  Unchecking target check box.", MsgBoxStyle.Information + MsgBoxStyle.OkOnly)
                            .pf1_p3_Check2.CheckState = CheckState.Unchecked 'thisform.pageframe1.page3.check2.value=false
                            '.pf1_p3_Check2.Refresh() 'thisform.pageframe1.page3.check2.refresh()
                            retval = True
                        Else
                            retval = True
                        End If
                    Else
                        'if val(ltrim(str(this.value))) > val(ltrim(str(thisform.gsel1.dataray[thisform.gsel1.list.listindex,32]))) or (thisform.pageframe1.page3.check3.value and val(ltrim(str(this.value)))<=val(ltrim(str(thisform.pageframe1.page3.text4.value)))) or val(ltrim(str(this.value)))<1
                        If Val(.pf1_p3_Text5.ToString.Trim) > Val(dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(31).ToString.Trim) _
                        Or (.pf1_p3_Check3.CheckState = CheckState.Checked And Val(.pf1_p3_Text5.ToString.Trim) <= Val(.pf1_p3_Text4.ToString.Trim)) _
                        Or Val(.pf1_p3_Text5.ToString.Trim) < 1 Then
                            MsgBox("Target step may not exceed total number of steps or be less than the baseline and must be greater than 0.  Unchecking target check box.", MsgBoxStyle.Information + MsgBoxStyle.OkOnly)
                            .pf1_p3_Check2.CheckState = CheckState.Unchecked 'thisform.pageframe1.page3.check2.value=false
                            '.pf1_p3_Check2.Refresh() 'thisform.pageframe1.page3.check2.refresh()
                            retval = True
                        Else
                            retval = True
                        End If
                    End If
                End If
                If Not retval Then
                    .pf1_p3_Text5.Invalidate() 'Return retval
                End If
            End If
        End With
    End Sub

    Friend Sub ActionOn_pf1_p3_Combo2_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)
        'holdlock = thisform.lockscreen
        'thisform.lockscreen=true
        With oTrainObj
            If inedit Then
                If Not which1key = 0 Then
                    Dim transfer As MsgBoxResult
                    transfer = MsgBox("Transfer responsibilities to another staff member?", MsgBoxStyle.Question + MsgBoxStyle.YesNo)
                    If transfer = vbYes Then
                        Dim z, newstaffkey As Integer
                        For z = 0 To allStaff.GetUpperBound(0)
                            If .pf1_p3_Combo2.Text.Trim = allStaff(z).StaffName.Trim Then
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
                            tq = "select resp_key from objectiv where objectiv.resp_key=" & dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(28).ToString.Trim + " and objectiv.client_key=" + openclikey.ToString.Trim
                            Try
                                XferStuffCmd.CommandText = tq
                                daXferStuff.SelectCommand = XferStuffCmd
                                daXferStuff.Fill(dsXferStuff, "objectiv")
                            Catch ex As Exception
                                MsgBox("Error:  Unable to select from Objectiv where resp_key = " & dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(28).ToString.Trim & " and objectiv.client_key=" & openclikey.ToString.Trim & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly, "Select Objectiv")
                            End Try

                            tq = "select resp_key from schedule where schedule.resp_key=" + dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(28).ToString.Trim + " and schedule.client_key=" + openclikey.ToString.Trim
                            Try
                                XferStuffCmd.CommandText = tq
                                daXferStuff.SelectCommand = XferStuffCmd
                                daXferStuff.Fill(dsXferStuff, "schedule")
                            Catch ex As Exception
                                MsgBox("Error:  Unable to select from Schedule where resp_key = " & dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(28).ToString.Trim & " and objectiv.client_key=" & openclikey.ToString.Trim & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly, "Select Schedule")
                            End Try
                            If dsXferStuff.Tables("objectiv").Rows.Count > 0 Then
                                If DeferredUpdateCount >= 0 Then
                                    z = DeferredUpdateRay.GetUpperBound(0) + 1
                                    ReDim Preserve DeferredUpdateRay(z)
                                Else
                                    ReDim DeferredUpdateRay(0)
                                    z = 0
                                End If
                                DeferredUpdateRay(z) = "update objectiv set objectiv.resp_key='" + newstaffkey.ToString.Trim + "' where objectiv.resp_key=" + which1key.ToString.Trim + " and objectiv.obj_key=" + dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(52).ToString.Trim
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
                                    DeferredUpdateRay(z) = "update schedule set schedule.resp_key='" + newstaffkey.ToString.Trim + "' where schedule.resp_key=" + which1key.ToString.Trim + " and schedule.obj_key=" + dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(52).ToString.Trim
                                    DeferredUpdateCount = DeferredUpdateCount + 1
                                Next
                            End If
                        ElseIf justthis Then
                            tq = "select resp_key from servobj where servobj.resp_key=" + dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(28).ToString.Trim + " and servobj.client_key=" + openclikey.ToString.Trim
                            Try
                                XferStuffCmd.CommandText = tq
                                daXferStuff.SelectCommand = XferStuffCmd
                                daXferStuff.Fill(dsXferStuff, "servobj")
                            Catch ex As Exception
                                MsgBox("Error:  Unable to select from Servobj where resp_key = " & dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(28).ToString.Trim & " and objectiv.client_key=" & openclikey.ToString.Trim & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly, "Select Servobj")
                            End Try

                            tq = "select resp_key from objectiv where objectiv.resp_key=" + dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(28).ToString.Trim + " and objectiv.client_key=" + openclikey.ToString.Trim
                            Try
                                XferStuffCmd.CommandText = tq
                                daXferStuff.SelectCommand = XferStuffCmd
                                daXferStuff.Fill(dsXferStuff, "objectiv")
                            Catch ex As Exception
                                MsgBox("Error:  Unable to select from Objectiv where resp_key = " & dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(28).ToString.Trim & " and objectiv.client_key=" & openclikey.ToString.Trim & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly, "Select Objectiv")
                            End Try

                            tq = "select resp_key from schedule where schedule.resp_key=" + dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(28).ToString.Trim + " and schedule.client_key=" + openclikey.ToString.Trim
                            Try
                                XferStuffCmd.CommandText = tq
                                daXferStuff.SelectCommand = XferStuffCmd
                                daXferStuff.Fill(dsXferStuff, "schedule")
                            Catch ex As Exception
                                MsgBox("Error:  Unable to select from Schedule where resp_key = " & dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(28).ToString.Trim & " and objectiv.client_key=" & openclikey.ToString.Trim & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly, "Select Schedule")
                            End Try

                            tq = "select resp_key from clients where clients.resp_key=" + dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(28).ToString.Trim + " and clients.client_key=" + openclikey.ToString.Trim
                            Try
                                XferStuffCmd.CommandText = tq
                                daXferStuff.SelectCommand = XferStuffCmd
                                daXferStuff.Fill(dsXferStuff, "clients")
                            Catch ex As Exception
                                MsgBox("Error:  Unable to select from Clients where resp_key = " & dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(28).ToString.Trim & " and objectiv.client_key=" & openclikey.ToString.Trim & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly, "Select Clients")
                            End Try

                            tq = "select bhvrsp_key from clients where clients.bhvrsp_key=" + dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(28).ToString.Trim + " and clients.client_key=" + openclikey.ToString.Trim
                            Try
                                XferStuffCmd.CommandText = tq
                                daXferStuff.SelectCommand = XferStuffCmd
                                daXferStuff.Fill(dsXferStuff, "clientsBHV")
                            Catch ex As Exception
                                MsgBox("Error:  Unable to select from Clients where bhvresp_key = " & dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(28).ToString.Trim & " and objectiv.client_key=" & openclikey.ToString.Trim & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly, "Select Clients")
                            End Try


                            tq = "select staff_key from teammemb where teammemb.staff_key=" + dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(28).ToString.Trim + " and teammemb.client_key=" + openclikey.ToString.Trim
                            Try
                                XferStuffCmd.CommandText = tq
                                daXferStuff.SelectCommand = XferStuffCmd
                                daXferStuff.Fill(dsXferStuff, "teammemb")
                            Catch ex As Exception
                                MsgBox("Error:  Unable to select from Teammemb where resp_key = " & dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(28).ToString.Trim & " and objectiv.client_key=" & openclikey.ToString.Trim & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly, "Select Teammemb")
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
                            tq = "select resp_key from servobj where servobj.resp_key=" + dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(28).ToString.Trim
                            Try
                                XferStuffCmd.CommandText = tq
                                daXferStuff.SelectCommand = XferStuffCmd
                                daXferStuff.Fill(dsXferStuff, "servobj")
                            Catch ex As Exception
                                MsgBox("Error:  Unable to select from Servobj where resp_key = " & dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(28).ToString.Trim & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly, "Select Servobj")
                            End Try

                            tq = "select resp_key from objectiv where objectiv.resp_key=" + dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(28).ToString.Trim
                            Try
                                XferStuffCmd.CommandText = tq
                                daXferStuff.SelectCommand = XferStuffCmd
                                daXferStuff.Fill(dsXferStuff, "objectiv")
                            Catch ex As Exception
                                MsgBox("Error:  Unable to select from Objectiv where resp_key = " & dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(28).ToString.Trim & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly, "Select Objectiv")
                            End Try

                            tq = "select resp_key from schedule where schedule.resp_key=" + dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(28).ToString.Trim
                            Try
                                XferStuffCmd.CommandText = tq
                                daXferStuff.SelectCommand = XferStuffCmd
                                daXferStuff.Fill(dsXferStuff, "schedule")
                            Catch ex As Exception
                                MsgBox("Error:  Unable to select from Schedule where resp_key = " & dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(28).ToString.Trim & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly, "Select Schedule")
                            End Try

                            tq = "select resp_key from clients where clients.resp_key=" + dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(28).ToString.Trim
                            Try
                                XferStuffCmd.CommandText = tq
                                daXferStuff.SelectCommand = XferStuffCmd
                                daXferStuff.Fill(dsXferStuff, "clients")
                            Catch ex As Exception
                                MsgBox("Error:  Unable to select from Clients where resp_key = " & dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(28).ToString.Trim & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly, "Select Clients")
                            End Try

                            tq = "select bhvrsp_key from clients where clients.bhvrsp_key=" + dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(28).ToString.Trim
                            Try
                                XferStuffCmd.CommandText = tq
                                daXferStuff.SelectCommand = XferStuffCmd
                                daXferStuff.Fill(dsXferStuff, "clientsBHV")
                            Catch ex As Exception
                                MsgBox("Error:  Unable to select from Clients where bhvresp_key = " & dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(28).ToString.Trim & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly, "Select Clients")
                            End Try

                            tq = "select resp_key from mpfelements where mpfelements.resp_key=" + dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(28).ToString.Trim
                            Try
                                XferStuffCmd.CommandText = tq
                                daXferStuff.SelectCommand = XferStuffCmd
                                daXferStuff.Fill(dsXferStuff, "mpfelements")
                            Catch ex As Exception
                                MsgBox("Error:  Unable to select from Mpfelements where resp_key = " & dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(28).ToString.Trim & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly, "Select Mpfelements")
                            End Try

                            tq = "select staff_key from teammemb where teammemb.staff_key=" + dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(28).ToString.Trim
                            Try
                                XferStuffCmd.CommandText = tq
                                daXferStuff.SelectCommand = XferStuffCmd
                                daXferStuff.Fill(dsXferStuff, "teammemb")
                            Catch ex As Exception
                                MsgBox("Error:  Unable to select from Teammemb where resp_key = " & dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(28).ToString.Trim & Chr(13) & Chr(10) & Chr(13) & Chr(10) & ex.Message, MsgBoxStyle.Critical + MsgBoxStyle.OkOnly, "Select Teammemb")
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
                            '        DeferredUpdateRay(z) = "update schedule set schedule.resp_key='" + newstaffkey.ToString.Trim + "' where schedule.resp_key=" + which1key.tostring.trim + " and schedule.obj_key=" + dsTrainObj.Tables("TrainObj").Rows(.Gsel1.DataGrid.CurrentRowIndex)(52).ToString.Trim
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
                                DeferredUpdateRay(z) = "update servobj set servobj.resp_key='" + newstaffkey.ToString.Trim + "' where servobj.resp_key=" + dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(28).ToString.Trim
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
                                DeferredUpdateRay(z) = "update objectiv set objectiv.resp_key='" + newstaffkey.ToString.Trim + "' where objectiv.resp_key=" + dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(28).ToString.Trim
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
                                DeferredUpdateRay(z) = "update schedule set schedule.resp_key='" + newstaffkey.ToString.Trim + "' where schedule.resp_key=" + dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(28).ToString.Trim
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
                                DeferredUpdateRay(z) = "update clients set clients.resp_key='" + newstaffkey.ToString.Trim + "' where clients.resp_key=" + dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(28).ToString.Trim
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
                                DeferredUpdateRay(z) = "update clients set clients.bhvrsp_key='" + newstaffkey.ToString.Trim + "' where clients.bhvrsp_key=" + dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(28).ToString.Trim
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
                                DeferredUpdateRay(z) = "update mpfelements set mpfelements.resp_key='" + newstaffkey.ToString.Trim + "' where mpfelements.resp_key=" + dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(28).ToString.Trim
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
                                DeferredUpdateRay(z) = "update teammemb set teammemb.staff_key='" + newstaffkey.ToString.Trim + "' where teammemb.staff_key=" + dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(28).ToString.Trim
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
                        dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex).EndEdit()
                        daTrainObj.Update(dsTrainObj.Tables("TrainObj"))
                        'thisform.formapply.click()
                        ActionOn_Apply_Click(sender, e)
                        'thisform.gsel1.dataload()
                        'thisform.pageframe1.page4.gsel7.dataload()
                        LoadSchedule()
                        'thisform.refreshme()
                    End If
                Else
                    Dim allstafrow As Integer
                    For allstafrow = 0 To allStaff.GetUpperBound(0)
                        If allStaff(allstafrow).StaffName.ToString.Trim = .pf1_p3_Combo2.Text.Trim Then
                            dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(28) = allStaff(allstafrow).StaffKey 'thisform.gsel1.dataray[thisform.gsel1.list.listindex,29]=allstafkey
                            Exit For
                        End If
                    Next
                End If
                'thisform.lockscreen = holdlock
            End If
        End With 'oTrainObj

    End Sub

    Friend Sub ActionOn_pf1_p3_Combo2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)
        which1key = dsTrainObj.Tables("TrainObj").Rows(oTrainObj.GSel1.DataGrid.CurrentRowIndex)(28) 'thisform.gsel1.dataray[thisform.gsel1.list.listindex,29]
    End Sub

    Friend Sub ActionOn_pf1_p3_Combo3_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)
        With oTrainObj
            If .pf1_p3_Combo3.SelectedIndex = 1 Then 'this.ListIndex = 2 Then
                dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(22) = True 'thisform.gsel1.dataray[thisform.gsel1.list.ListIndex,23]=true
            Else
                dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(22) = False 'thisform.gsel1.dataray[thisform.gsel1.list.ListIndex,23]=false
            End If
        End With 'oTrainObj
        'thisform.pageframe1.page3.check1.Refresh()

    End Sub
    Private Sub SchedEnabler(ByRef param As Boolean)
        With oTrainObj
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
        End With 'oTrainObj
        'dodefault()
        'this.parent.location_combo.setfocus()

    End Sub
    Friend Sub ActionOn_Gsel2_DataGrid_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs) 'Handles .Gsel2.DataGrid.CurrentCellChanged
        'If .TabPage4.Visible Then 'thisform.pageframe1.pagecount > 3 Then
        '    'allstaffrow = 0
        '    'allstaffelem=ascan(allstaff,thisform.pageframe1.page4.gsel7.dataray[max(1,thisform.pageframe1.page4.gsel7.list.listindex),28])
        '    'If allstaffelem > 0 Then
        '    '    allstaffrow = asubscript(allStaff, allstaffelem, 1)
        '    'End If
        '    'thisform.pageframe1.page4.resp_combo.listindex = allstaffrow
        '    'this.parent.refreshthis()
        '    Dim z As Integer
        '    For z = 0 To allStaff.GetUpperBound(0)
        '        If allStaff(z, 1) = dsSched.Tables("Sched").Rows(.Gsel2.DataGrid.CurrentRowIndex)(27) Then
        '            .pf1_p4_resp_Combo.SelectedIndex = z
        '            Exit For
        '        End If
        '    Next
        'End If
        SchedResp()
    End Sub

    Friend Sub ActionOn_pf1_p4_time_Text_ValueChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) 'Handles pf1_p4_time_Text.ValueChanged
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
        'dsSched.Tables("Sched").Rows(.Gsel2.DataGrid.CurrentRowIndex)(26) = dsSched.Tables("Sched").Rows(.Gsel2.DataGrid.CurrentRowIndex)(4)
    End Sub

    Friend Sub ActionOn_pf1_p4_mon_CheckBox1_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)
        With oTrainObj
            If .pf1_p4_rmon_CheckBox8.CheckState = True And Not .pf1_p4_mon_CheckBox1.CheckState = True Then
                .pf1_p4_rmon_CheckBox8.CheckState = False
                '.rmon_checkbox8.refresh()
            End If
        End With 'oTrainObj

    End Sub

    Friend Sub ActionOn_pf1_p4_tues_CheckBox2_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)
        With oTrainObj
            If .pf1_p4_rtues_CheckBox9.CheckState = True And Not .pf1_p4_tues_CheckBox2.CheckState = True Then
                .pf1_p4_rtues_CheckBox9.CheckState = False
                '.rtues_checkbox9.refresh()
            End If
        End With

    End Sub

    Friend Sub ActionOn_pf1_p4_wed_CheckBox3_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)
        With oTrainObj
            If .pf1_p4_rwed_CheckBox10.CheckState = True And Not .pf1_p4_wed_CheckBox3.CheckState = True Then
                .pf1_p4_rwed_CheckBox10.CheckState = False
                '.pf1_p4_rwed_CheckBox10.Refresh()
            End If
        End With

    End Sub

    Friend Sub ActionOn_pf1_p4_thur_checkbox4_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)
        With oTrainObj
            If .pf1_p4_rthur_CheckBox11.CheckState = True And Not .pf1_p4_thur_checkbox4.CheckState = True Then
                .pf1_p4_rthur_CheckBox11.Checked = False
                '.pf1_p4_rthur_checkbox11.refresh()
            End If
        End With

    End Sub

    Friend Sub ActionOn_pf1_p4_fri_CheckBox5_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)
        With oTrainObj
            If .pf1_p4_rfri_CheckBox12.CheckState = True And Not .pf1_p4_fri_CheckBox5.CheckState = True Then
                .pf1_p4_rfri_CheckBox12.Checked = False
                '.pf1_p4_rfri_checkbox12.refresh()
            End If
        End With

    End Sub

    Friend Sub ActionOn_pf1_p4_sat_CheckBox6_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)
        With oTrainObj
            If .pf1_p4_rsat_CheckBox13.CheckState = True And Not .pf1_p4_sat_CheckBox6.CheckState = True Then
                .pf1_p4_rsat_CheckBox13.Checked = False
                '.pf1_p4_rsat_checkbox13.refresh()
            End If
        End With
    End Sub

    Friend Sub ActionOn_pf1_p4_sun_CheckBox7_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)
        With oTrainObj
            If .pf1_p4_rsun_CheckBox14.CheckState = True And Not .pf1_p4_sun_CheckBox7.CheckState = True Then
                .pf1_p4_rsun_CheckBox14.Checked = False
                '.pf1_p4_rsun_checkbox14.refresh()
            End If
        End With

    End Sub

    Friend Sub ActionOn_pf1_p4_rmon_CheckBox8_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)
        With oTrainObj
            If .pf1_p4_rmon_CheckBox8.CheckState = True Then
                .pf1_p4_mon_CheckBox1.Checked = True
            End If
        End With
    End Sub

    Friend Sub ActionOn_pf1_p4_rtues_CheckBox9_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)
        With oTrainObj
            If .pf1_p4_rtues_CheckBox9.CheckState = True Then
                .pf1_p4_tues_CheckBox2.Checked = True
            End If
        End With

    End Sub

    Friend Sub ActionOn_pf1_p4_rwed_CheckBox10_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)
        With oTrainObj
            If .pf1_p4_rwed_CheckBox10.CheckState = True Then
                .pf1_p4_wed_CheckBox3.Checked = True
            End If
        End With

    End Sub

    Friend Sub ActionOn_pf1_p4_rthur_CheckBox11_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)
        With oTrainObj
            If .pf1_p4_rthur_CheckBox11.CheckState = True Then
                .pf1_p4_thur_checkbox4.Checked = True
            End If
        End With

    End Sub

    Friend Sub ActionOn_pf1_p4_rfri_CheckBox12_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)
        With oTrainObj
            If .pf1_p4_rfri_CheckBox12.CheckState = True Then
                .pf1_p4_fri_CheckBox5.Checked = True
            End If
        End With

    End Sub

    Friend Sub ActionOn_pf1_p4_rsat_CheckBox13_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)
        With oTrainObj
            If .pf1_p4_rsat_CheckBox13.CheckState = True Then
                .pf1_p4_sat_CheckBox6.Checked = True
            End If
        End With

    End Sub

    Friend Sub ActionOn_pf1_p4_rsun_CheckBox14_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)
        With oTrainObj
            If .pf1_p4_rsun_CheckBox14.CheckState = True Then
                .pf1_p4_sun_CheckBox7.Checked = True
            End If

        End With
    End Sub

    Friend Sub ActionOn_pf1_p4_objno_Combo_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)
        With oTrainObj
            If Not past Then
                dsSched.Tables("Sched").Rows(.GSel2.DataGrid.CurrentRowIndex)(28) = objnoray(.pf1_p4_objno_Combo.SelectedIndex, 1)
            End If
        End With 'oTrainObj

    End Sub

    Friend Sub ActionOn_pf1_p4_resp_Combo_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)
        With oTrainObj
            Dim z As Integer
            For z = 0 To allStaff.GetUpperBound(0)
                If allStaff(z).StaffName.Trim = .pf1_p4_resp_Combo.Text.Trim Then
                    dsSched.Tables("Sched").Rows(.GSel2.DataGrid.CurrentRowIndex)(27) = allStaff(z).StaffKey
                    Exit For
                End If
            Next
        End With
    End Sub
    Friend Sub ActionOn_pf1_p4_Spinner1_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs)
        TimeClash()
    End Sub
    Friend Sub ActionOn_pf1_p4_Spinner2_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs) 'Handles pf1_p4_Spinner2.Validating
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
    Friend Sub ActionOn_pf1_p1_Text3_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)
        With oTrainObj
            TextToCheck = .pf1_p1_Text3.Text
            ControlBeingChecked = .pf1_p1_Text3
            .btnSpellChkr.Enabled = True
        End With
    End Sub
    Friend Sub ActionOn_pf1_p1_Text4_GotFocus(ByVal sender As System.Object, ByVal e As System.EventArgs)
        With oTrainObj
            TextToCheck = .pf1_p1_Text4.Text
            ControlBeingChecked = .pf1_p1_Text4
            .btnSpellChkr.Enabled = True
        End With
    End Sub
    Friend Sub ActionOn_pf1_p1_Text1_GotFocus(ByVal sender As System.Object, ByVal e As System.EventArgs)
        With oTrainObj
            TextToCheck = .pf1_p1_Text1.Text
            ControlBeingChecked = .pf1_p1_Text1
            .btnSpellChkr.Enabled = True
        End With
    End Sub
    Friend Sub ActionOn_Edit1_GotFocus(ByVal sender As System.Object, ByVal e As System.EventArgs)
        With oTrainObj
            TextToCheck = .Edit1.Text
            ControlBeingChecked = .Edit1
            .btnSpellChkr.Enabled = True
        End With
    End Sub
    Friend Sub ActionOn_pf2_p1_Edit1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)
        With oTrainObj
            TextToCheck = .pf2_p1_Edit1.Text
            ControlBeingChecked = .pf2_p1_Edit1
            .btnSpellChkr.Enabled = True
        End With
    End Sub
    Friend Sub ActionOn_pf2_p2_Edit1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)
        With oTrainObj
            TextToCheck = .pf2_p2_Edit1.Text
            ControlBeingChecked = .pf2_p2_Edit1
            .btnSpellChkr.Enabled = True
        End With
    End Sub
    Friend Sub ActionOn_pf2_p3_Edit1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) 'Handles pf2_p3_Edit1.GotFocus
        With oTrainObj
            TextToCheck = .pf2_p3_Edit1.Text
            ControlBeingChecked = .pf2_p3_Edit1
            .btnSpellChkr.Enabled = True
        End With
    End Sub
    Friend Sub ActionOn_pf2_p4_Edit1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)
        With oTrainObj
            TextToCheck = .pf2_p4_Edit1.Text
            ControlBeingChecked = .pf2_p4_Edit1
            .btnSpellChkr.Enabled = True
        End With
    End Sub
    Friend Sub ActionOn_pf2_p1_Edit5_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)
        With oTrainObj
            TextToCheck = .pf2_p5_Edit1.Text
            ControlBeingChecked = .pf2_p5_Edit1
            .btnSpellChkr.Enabled = True
        End With
    End Sub
    Friend Sub ActionOn_pf2_p6_Edit1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)
        With oTrainObj
            TextToCheck = .pf2_p6_Edit1.Text
            ControlBeingChecked = .pf2_p6_Edit1
            .btnSpellChkr.Enabled = True
        End With
    End Sub
    Friend Sub ActionOn_pf1_p2_Text1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)
        With oTrainObj
            TextToCheck = .pf1_p2_Text1.Text
            ControlBeingChecked = .pf1_p2_Text1
            .btnSpellChkr.Enabled = True
        End With
    End Sub
    Friend Sub ActionOn_pf1_p2_Edit1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)
        With oTrainObj
            TextToCheck = .pf1_p2_Edit1.Text
            ControlBeingChecked = .pf1_p2_Edit1
            .btnSpellChkr.Enabled = True
        End With
    End Sub
    Friend Sub ActionOn_pf1_p2_Edit1_LostFocus(ByVal sender As Object, ByVal e As System.EventArgs)
        SeeRightFields()
        Dim sourcecol, sourcecol2 As Integer
        Dim delimStr As String = Chr(13)
        Dim cr As Char() = delimStr.ToCharArray()
        Dim workarray As String()

        With oTrainObj
            If dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(13) = 1 _
            Or dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(8) = 1 Then
                sourcecol = 12
                sourcecol2 = 13
            Else
                sourcecol = 31
                sourcecol2 = 32
            End If
            workarray = .pf1_p2_Edit1.Text.Split(cr)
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
            .pf1_p2_Edit1.Text = ""
            For zz = 0 To workarray.GetUpperBound(0)
                If workarray(zz) <> "" Then
                    .pf1_p2_Edit1.Text = .pf1_p2_Edit1.Text & workarray(zz) & Chr(13) & Chr(10)
                End If
            Next
            '.dataray[max(1,.list.listindex),sourcecol2]=ct
            dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(sourcecol2) = workarray.GetUpperBound(0) + 1
            'if thisform.pageframe1.page2.optiongroup1.value=1 and  thisform.pageframe1.page2.optiongroup4.value=2 and  ""<>trim(this.value)  and  ""<>trim(this.parent.edit2.value)
            If .pf1_p2_og1_Option1.Checked And .pf1_p2_og4_Option2.Checked _
            And "" <> .pf1_p2_Edit1.Text.Trim And "" <> .pf1_p2_Edit2.Text.Trim Then
                'thisform.gsel1.dataray[max(1,thisform.gsel1.list.ListIndex),34]=true
                dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(33) = True
            Else
                'thisform.gsel1.dataray[max(1,thisform.gsel1.list.ListIndex),34]=false
                dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(33) = False
            End If
        End With
    End Sub
    Friend Sub ActionOn_pf1_p2_Edit2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)
        With oTrainObj
            TextToCheck = .pf1_p2_Edit2.Text
            ControlBeingChecked = .pf1_p2_Edit2
            .btnSpellChkr.Enabled = True
        End With
    End Sub
    Friend Sub ActionOn_pf1_p2_Edit2_LostFocus(ByVal sender As Object, ByVal e As System.EventArgs)
        'count perf. levels, get rid of blank lines, store count to perflevelcount field.
        Dim delimStr As String = Chr(13)
        Dim cr As Char() = delimStr.ToCharArray()
        Dim workarray As String()

        With oTrainObj
            workarray = .pf1_p2_Edit2.Text.Split(cr)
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
            .pf1_p2_Edit2.Text = ""
            For zzz = zz To workarray.GetUpperBound(0)
                .pf1_p2_Edit2.Text = .pf1_p2_Edit2.Text & workarray(zz) & Chr(13) & Chr(10)
            Next
            ' set datagrid column 17 (16) for count
            ' set datagrid column 34 (33) for totaltask boolean

            'thisform.gsel1.dataray[max(1,thisform.gsel1.list.listindex),17]=ct
            dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(16) = workarray.GetUpperBound(0) + 1
            'if thisform.pageframe1.page2.optiongroup1.value=1 and  thisform.pageframe1.page2.optiongroup4.value=2 and  ""<>trim(this.value)  and  ""<>trim(this.parent.edit1.value)
            If .pf1_p2_og1_Option1.Checked And .pf1_p2_og4_Option2.Checked _
            And "" <> .pf1_p2_Edit2.Text.Trim And "" <> .pf1_p2_Edit1.Text.Trim Then
                'thisform.gsel1.dataray[max(1,thisform.gsel1.list.ListIndex),34]=true
                dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(33) = True
            Else
                'thisform.gsel1.dataray[max(1,thisform.gsel1.list.ListIndex),34]=false
                dsTrainObj.Tables("TrainObj").Rows(.GSel1.DataGrid.CurrentRowIndex)(33) = False
            End If
        End With
    End Sub
    Friend Sub ActionOn_pf1_p3_Edit1_GotFocus(ByVal sender As System.Object, ByVal e As System.EventArgs)
        With oTrainObj
            TextToCheck = .pf1_p3_Edit1.Text
            ControlBeingChecked = .pf1_p3_Edit1
            .btnSpellChkr.Enabled = True
        End With
    End Sub
    Friend Sub ActionOn_pf1_p4_progtitle_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)
        With oTrainObj
            TextToCheck = .pf1_p4_progtitle_Text.Text
            ControlBeingChecked = .pf1_p4_progtitle_Text
            .btnSpellChkr.Enabled = True
        End With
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

End Class
