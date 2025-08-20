Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection
Imports VFPToolkit.arrays
Imports VFPToolkit.dates
Imports VFPToolkit.dialogs
Imports VFPToolkit.common
Imports VFPToolkit.environment
Imports VFPToolkit.files
Imports VFPToolkit.help
Imports VFPToolkit.math
Imports VFPToolkit.strings
Imports VFPToolkit.vfpData
Public Class cusBehaviorReportScreen

    Friend WithEvents oMainForm As PPSDotNet.Form1
    Private oReportScreen As cntReportScreen

    'Data Adapters
    Friend da_ppsRepo As New OdbcDataAdapter

    'Data Sets
    Friend ds_ppsRepo As New DataSet

    'Connections
    Private ppsRepo_Connection As New OdbcConnection(strconn)

    'ODBC Commands
    Private ppsRepo_Cmd As OdbcCommand

    'ODBC Transactions
    Private ppsRepo_Trans As OdbcTransaction

    'Transaction Flags
    Friend ppsRepo_TransCommitted As Boolean


    Private DoDates As Boolean = False
    Private PrevReviewPrint As Boolean
    Private Archiverpt As Boolean
    Private DidNother, DoAll As Boolean
    Private DocuTitle As String
    Private OrderViewByClause As String = ""
    Private RptTblNames() As struTableNames
    Private DBF2Repo As String
    Private Query2Run As String
    Private SaveQuery2Run As String
    Private Proc2Run As String
    Private ProcInFile As String
    Private RepoType As String
    Private NameOfDateField As String
    Private OrderedBy As String
    Private WhereClause As String
    Private CanScreen, CanFile As Boolean
    Private ClientKey As Integer
    Private StaffKey As Integer
    Private ppsRepoKey As Integer
    Private ReferToOne As String
    Private ReferToOther As String
    Private bhvPlanSelectedKey As Integer
    Friend Structure struBhvPlans
        Friend BehavObjNo As String
        Friend BehavTitle As String
        Friend BhvPln_Key As Integer
    End Structure
    Friend bhvPlans() As struBhvPlans
    Friend AllLivUnit() As String
    Friend AllNature() As String
    Friend AllPlace() As String
    Friend AllInjuryType() As String
    Friend AllSeverity() As String
    Friend Structure struAggressor
        Friend AggressorFull As String
        Friend AggressorFirst As String
        Friend AggressorLast As String
    End Structure
    Friend AllAgg() As struAggressor
    Friend Structure struAuth
        Friend Staff As String
        Friend StaffKey As Integer
    End Structure
    Friend AuthoRay() As struAuth
    Friend CategoRay() As String
    Friend DiscipRay() As String
    Friend aiLocs() As String
    Friend Structure struSelector
        Friend byClient As Boolean
        Friend byAI As Boolean
        Friend byAssessments As Boolean
        Friend byDate As Boolean
        Friend byDateRange As Boolean
        Friend DefaultDateRange As String
        Friend DateRangeQty As Integer
        Friend byPlanFolder As Boolean
        Friend byServObj As Boolean
        Friend byLocation As Boolean
        Friend byStaff As Boolean
        Friend byDayOfWeek As Boolean
        Friend BetweenStaysDte As Boolean
        Friend byDomain As Boolean
        Friend byCategory As Boolean
        Friend byLibItems As Boolean
        Friend byPrograms As Boolean
        Friend FillDates As Boolean
        Friend byAudit As Boolean
        Friend SignDocument As Boolean
        Friend byEventLog As Boolean
    End Structure
    Friend SelectorArray(0) As struSelector
    Friend Structure struPlanFolders
        Friend strEffective As String
        Friend MeetTime As Date
        Friend Effective As Date
        Friend PlanKey As Integer
        Friend Plan() As Byte
    End Structure
    Friend AllPlanFolders() As struPlanFolders
    Friend Structure struObj
        Friend Title As String
        Friend ObjNo As String
        Friend Program As String
        Friend Table As String
        Friend KeyName As String
        Friend Key As Integer
    End Structure
    Friend SelectedObjArray() As struObj
    Friend UnSelectedObjArray() As struObj
    Friend AllObj() As struObj
    Friend PlanKey As Integer
    Friend PlanEffective As Date
    Friend AllServices() As String
    Friend AllLocation() As String
    Friend UserNames() As String
    Friend CommandTypes() As String
    Friend Label12Top As Integer
    Friend ReferToAll As String
    Friend RevCount As Integer
    Friend Structure struDocuments
        Friend strDate As String
        Friend DocType As String
        Friend RepoType As String
        Friend DocumentKey As Integer
    End Structure
    Friend ThisPlanRevisions() As struDocuments
    Friend Structure struPrograms
        Friend Description As String
        Friend ProgramKey As Integer
    End Structure
    Friend ProgLib() As struPrograms
    Friend SelectedObjCount As Integer
    Friend DomainName As String
    Friend PlComboRowSource As String = ""
    Friend SelPlanRowSource As String = ""
    Friend Structure struProgNotes
        Friend DocTitle As String
        Friend Ddate As Date
        Friend DocType As String
        Friend DocumentKey As Integer
    End Structure
    Friend PrevProgNotes() As struProgNotes
    Friend KeyWord As String
    Friend PlanName As String
    Friend ProgKey As Integer
    Friend RevisionKey As Integer
    Friend Structure struCarePlan
        Friend CarePlanName As String
        Friend CarePlanKey As Integer
    End Structure
    Friend AllCarePlan() As struCarePlan

    Private lFirstTime As Boolean = True

    Friend Sub ActionOnReportScreen_Load(ByRef oCtrl As cntReportScreen, ByRef oForm As PPSDotNet.Form1)

        oReportScreen = oCtrl
        oMainForm = oForm

        If lFirstTime Then
            lFirstTime = False

            ' Bind the various container controls 
            ' to procedures of this class
            '------------------------------------
            PerformLogicBindings()

            LoadComboBoxes()
            LoadReport()
            FormatContainer()
            'Else
            '    restarttransactions()
        End If


    End Sub 'ActionOnReportScreen_Load

    Private Sub FormatContainer()
        With oReportScreen
            .Visible = False

            .btnSpellChkr.Visible = False
            .btnSpellChkr.Enabled = False
            .btnApply.Visible = False
            .btnOK.Text = "Generate"
            .btnCancel.Text = "Exit"
            ReDim RptTblNames(TableNames.GetUpperBound(0))
            Dim tq As String
            Dim a As Integer
            For a = 0 To TableNames.GetUpperBound(0)
                RptTblNames(a).TableName = TableNames(a).TableName
                RptTblNames(a).TableKeyName = TableNames(a).TableKeyName
            Next
            .ReportName.Text = RptName.Trim


            ClientKey = openclikey
            StaffKey = userstafky
            ppsRepoKey = ppsrepno
            'If Type("eventlogform") = "O" Then
            '    If EventLogForm.date_checked = 0 Then
            '        .datefrom.value = EventLogForm.date_value1
            '        .dateto.value = EventLogForm.date_value2
            '    Else
            .DateFrom.Value = #1/1/1900#
            .DateTo.Value = #1/1/1900#
            '    End If
            'End If
            If RptName = "Institutional Summary" Or _
            RptName = "Restraint House Report" Or _
            RptName = "Restraint Summary Report" Or _
            RptName = "Team Summary Report" Then
                '.Lockscreen = False
                .Visible = False
                'do form repogen with .Rptname, .proc2run
                MsgBox("Need to code screen RepoGen", MsgBoxStyle.Information + MsgBoxStyle.OkOnly)
                .Visible = False

            End If
            'Close(Data)
            'if vartype(dacliwind) == "O"
            '        dacliwind.visible = True
            '    End If
            '    .Visible = False
            '    pendingaction = "killreposcr()"
            '    Else
            '''*!*	    IF "personal goals" = TRIM(LOWER(.Rptname))  and  ""<>refertogoal
            '''*!*	      .ReportNa.text = refertogoal
            '''*!*	    else
            '    .ReportNa.text = .Rptname
            '''*!*	    endif
            '* Hide all controls
            .Label22.Visible = False
            .Label23.Visible = False
            .ReviewCombo.Visible = False
            .CliText.Visible = False
            .CliBox.Visible = False
            .CliBox.Enabled = False
            .Label2.Visible = False
            .Label3.Visible = False
            .Label4.Visible = False
            .DateFrom.Enabled = False
            .DateFrom.Visible = False
            .DateTo.Enabled = False
            .DateTo.Visible = False
            .SelCli.Enabled = False
            .SelCli.Visible = False
            .Flnmetxt.Visible = False
            .FlnmeBox.Visible = False
            .FlnmeBox.Enabled = False
            .FLbrowse.Visible = False
            .LuCombo.Visible = False
            .NatCombo.Visible = False
            .PlCombo.Visible = False
            .AggCombo.Visible = False
            .ITCombo.Visible = False
            .SevCombo.Visible = False
            .StaffTxt.Visible = False
            .StaffBox.Visible = False
            .Label6.Visible = False
            .SelStaff.Visible = False
            .LuCombo.Enabled = False
            .NatCombo.Enabled = False
            .PlCombo.Enabled = False
            .AggCombo.Enabled = False
            .ITCombo.Enabled = False
            .SevCombo.Enabled = False
            .StaffBox.Enabled = False
            .SelStaff.Enabled = False
            .LoCombo.Enabled = False
            .LoCombo.Visible = False
            .Label5.Visible = False
            .Label7.Visible = False
            .Label8.Visible = False
            .ObjBox.Visible = False
            .SelObj.Visible = False
            .ObjBox.Enabled = False
            .SelObj.Enabled = False
            .Label9.Visible = False
            .Label10.Visible = False
            .Label12.Visible = False
            .Label13.Visible = False
            .Label16.Visible = False
            .DomBox.Visible = False
            .DomBox.Enabled = False
            .ProgBox.Visible = False
            .ProgBox.Enabled = False
            .SelDom.Visible = False
            .SelDom.Enabled = False
            .SelProg.Visible = False
            .SelProg.Enabled = False
            .Label21.Visible = False
            .Label20.Visible = False
            .PlanBox.Visible = False
            .SelPlan.Visible = False
            .PlanBox.Enabled = False
            .SelPlan.Enabled = False
            If Proc2Run.ToUpper = "BOSBEHAV" Then
                .OptionGroup1.Visible = False
                .Label18.Visible = True
                .Label18.Text = "Report will be displayed in Crystal Reports"
                .Label19.Visible = False
                .PrinterSelector.Visible = False
                .PrintSetup.Visible = False
            ElseIf Not CanScreen Or CanFile Then
                .RadioButton1.Checked = True
                .OptionGroup1.Enabled = False
                .RadioButton2.Enabled = False
                .RadioButton3.Enabled = False
                '*if  not  ( upper(.Proc2Run)="PNOTE3"  or  upper(.Proc2Run)="PNOTESUM"  or  upper(.Proc2Run)="PN3WORD"  or  upper(.Proc2Run)="PNSUWORD"  or  upper(.Proc2Run)="REPORT_O"  or  upper(.Proc2Run)="TTGRAPH"  or  upper(.repotype)="REPORT FORM")
                If Not Proc2Run.ToUpper = "PNOTE3" Or _
                       Proc2Run.ToUpper = "PNOTESUM" Or _
                       Proc2Run.ToUpper = "REPORT_O" Or _
                       Proc2Run.ToUpper = "TTGRAPH" Or _
                       RepoType.ToUpper = "REPORT FORM" Then
                    .OptionGroup1.Visible = False
                    .Label18.Visible = True
                    .Label19.Visible = False
                    .PrinterSelector.Visible = False
                    .PrintSetup.Visible = False
                End If
            ElseIf Not CanScreen Then
                .RadioButton2.Text = "Screen"
            ElseIf Not CanFile Then
                .RadioButton3.Text = "File"
            End If
            ReferToOne = "One " + ReferToCli.Trim
            ReferToOther = "Other " + ReferToCli.Trim
            If ReferToOne.Trim = "One Person" Or ReferToOther.Trim = "Other Person" Then
                ReferToAll = "All People"
            Else
                ReferToAll = "All " + mkplural(ReferToCli).Trim
            End If
            '* if for 1 client or multiple clients
            If SelectorArray(0).byClient Then
                .Check9.Visible = True
                .CliText.Visible = True
                .CliText.Text = Trim(ReferToCli)
                .CliBox.Visible = True
                .CliBox.Enabled = True
                If RptName.IndexOf(ReferToCP) > 0 Then
                    .Label21.Visible = True
                    .PlanBox.Visible = True
                    .PlanBox.Items.Add("All " + ReferToCP.Trim + "s")
                    .PlanBox.Items.Add("One " + ReferToCP.Trim)
                    .PlanBox.SelectedIndex = 0
                End If
                If 0 < openclikey Then
                    If ReferToOne.Trim = "One Person" Or ReferToOne.Trim = "Other Person" Then
                        .CliBox.Items.Add(openfirst.Trim + (" " + openmiddle).Trim + " " + openlast.Trim)
                        .CliBox.Items.Add("Other " + ReferToCli.Trim)
                        .CliBox.Items.Add("All People")
                    Else
                        .CliBox.Items.Add(openfirst.Trim + (" " + openmiddle).Trim + " " + openlast.Trim)
                        .CliBox.Items.Add("Other " + ReferToCli.Trim)
                        .CliBox.Items.Add("All " + mkplural(ReferToCli).Trim)
                    End If
                    .ObjBox.Enabled = True
                    .CliBox.SelectedIndex = 0
                Else
                    If ReferToOne.Trim = "One Person" Or ReferToOther.Trim = "Other Person" Then
                        .CliBox.Items.Add(ReferToOne.Trim)
                        .CliBox.Items.Add("All People")
                    Else
                        .CliBox.Items.Add("Other " + ReferToCli.Trim)
                        .CliBox.Items.Add("All " + mkplural(ReferToCli).Trim)
                    End If
                    .ObjBox.Enabled = False
                    .SelCli.Enabled = False
                    .SelCli.Visible = False
                    .Label4.Visible = False
                    .CliBox.SelectedIndex = 1
                End If
                If openclikey > 0 Then
                    Dim rat As Integer
                    Dim FoundCli As Boolean = False
                    For rat = 0 To allClient.GetUpperBound(0)
                        If openclikey = allClient(rat).clikey Then
                            FoundCli = True
                            Exit For
                        End If
                    Next
                    If FoundCli Then
                        .SelCli.SelectedIndex = rat
                    End If
                    If RptName = "Behavior Support Plan" And multibhvplans Then
                        tq = "select objno as behavobjno,title as behavtitle,bhvpln_key from bhvplans where bhvplans.client_key=" + ClientKey.ToString.Trim
                        Try
                            ppsRepo_Cmd.CommandText = tq
                            da_ppsRepo.SelectCommand = ppsRepo_Cmd
                            da_ppsRepo.Fill(ds_ppsRepo, "oBP")
                            Dim bpcount As Integer = -1
                            If ds_ppsRepo.Tables("oBP").Rows.Count > 0 Then
                                ReDim Preserve bhvPlans(ds_ppsRepo.Tables("oBP").Rows.Count - 1)
                                For bpcount = 0 To ds_ppsRepo.Tables("oBP").Rows.Count - 1
                                    bpcount = bpcount + 1
                                    bhvPlans(bpcount).BehavObjNo = ds_ppsRepo.Tables("oBP").Rows(bpcount)(0).trim '.Fields("BEHAVOBJNO").Value
                                    bhvPlans(bpcount).BehavTitle = ds_ppsRepo.Tables("oBP").Rows(bpcount)(1).trim 'oBP.Fields("BEHAVTITLE").Value
                                    bhvPlans(bpcount).BhvPln_Key = ds_ppsRepo.Tables("oBP").Rows(bpcount)(2).trim 'oBP.Fields("BHVPLN_KEY").Value
                                Next
                            End If
                            If bpcount = 0 Then
                                bhvPlanSelectedKey = bhvPlans(0).BhvPln_Key
                                .Label20.Visible = False
                                .SelPlan.Visible = False
                                .SelPlan.Enabled = False
                            ElseIf bpcount = -1 Then
                                bhvPlanSelectedKey = 0
                                ReDim Preserve bhvPlans(0)
                                .Label20.Visible = False
                                .SelPlan.Visible = False
                                .SelPlan.Enabled = False
                                bhvPlans(0).BehavObjNo = ""
                                bhvPlans(0).BehavTitle = ""
                                bhvPlans(0).BhvPln_Key = 0
                            Else
                                .Label20.Text = "Select Behavior Plan"
                                .Label20.Visible = True
                                .SelPlan.Visible = True
                                .SelPlan.Enabled = True
                                '.SelPlan.columnCount = 2
                                '.SelPlan.columnlines = False
                                '.SelPlan.rowsource = ".bhvplans"
                                '.SelPlan.requery()
                                For rat = 0 To bhvPlans.GetUpperBound(0)
                                    .SelPlan.Items.Add(bhvPlans(rat).BehavObjNo.Trim + " - " + bhvPlans(rat).BehavTitle.Trim)
                                Next
                                SelPlanRowSource = "bhvPlans"
                            End If
                        Catch ex As Exception
                            bhvPlanSelectedKey = 0
                            ReDim Preserve bhvPlans(0)
                            .Label20.Visible = False
                            .SelPlan.Visible = False
                            .SelPlan.Enabled = False
                            bhvPlans(0).BehavObjNo = ""
                            bhvPlans(0).BehavTitle = ""
                            bhvPlans(0).BhvPln_Key = 0
                        End Try
                    End If
                End If
            End If
            '* if for AI
            If SelectorArray(0).byAI Then
                '* load combo boxes

                '* populate array of Living Units
                tq = "select item from piklist where fieldd = 'AI.LIVINGUNIT'"
                Try
                    ppsRepo_Cmd.CommandText = tq
                    da_ppsRepo.SelectCommand = ppsRepo_Cmd
                    da_ppsRepo.Fill(ds_ppsRepo, "livunits")
                Catch ex As Exception

                End Try
                Dim dog As Integer
                If ds_ppsRepo.Tables("livunits").Rows.Count > 0 Then 'Not oList.eof Then
                    ReDim AllLivUnit(ds_ppsRepo.Tables("livunits").Rows.Count - 1)
                    For dog = 0 To ds_ppsRepo.Tables("livunits").Rows.Count - 1
                        AllLivUnit(dog) = ds_ppsRepo.Tables("livunits").Rows(dog)(0)
                        .LuCombo.Items.Add(AllLivUnit(dog))
                    Next
                Else
                    ReDim AllLivUnit(0)
                    AllLivUnit(0) = ""
                    .LuCombo.Items.Add("")
                End If

                '* populate array of Natures
                tq = "select item from piklist where fieldd = 'AI.NATURE'"
                Try
                    ppsRepo_Cmd.CommandText = tq
                    da_ppsRepo.SelectCommand = ppsRepo_Cmd
                    da_ppsRepo.Fill(ds_ppsRepo, "nature")
                Catch ex As Exception

                End Try
                If ds_ppsRepo.Tables("nature").Rows.Count > 0 Then
                    ReDim AllNature(ds_ppsRepo.Tables("nature").Rows.Count - 1)
                    For dog = 0 To ds_ppsRepo.Tables("nature").Rows.Count - 1 'Do While Not olist.eof
                        AllNature(dog) = ds_ppsRepo.Tables("nature").Rows(dog)(0)
                        .NatCombo.Items.Add(AllNature(dog))
                    Next
                Else
                    ReDim AllNature(0)
                    AllNature(0) = ""
                    .NatCombo.Items.Add("")
                End If
                .NatCombo.SelectedIndex = 0

                '* Populate array of Places
                tq = "select item from piklist where fieldd = 'AI.PLACE'"
                Try
                    ppsRepo_Cmd.CommandText = tq
                    da_ppsRepo.SelectCommand = ppsRepo_Cmd
                    da_ppsRepo.Fill(ds_ppsRepo, "place")
                Catch ex As Exception

                End Try
                If ds_ppsRepo.Tables("place").Rows.Count > 0 Then
                    ReDim AllPlace(ds_ppsRepo.Tables("place").Rows.Count - 1)
                    For dog = 0 To ds_ppsRepo.Tables("place").Rows.Count - 1
                        AllPlace(dog) = ds_ppsRepo.Tables("place").Rows(dog)(0)
                        .PlCombo.Items.Add(AllPlace(dog))
                    Next
                Else
                    ReDim AllPlace(0)
                    AllPlace(0) = ""
                    .PlCombo.Items.Add("")
                End If
                PlComboRowSource = "AllPlace"
                .PlCombo.SelectedIndex = 0

                '* Populate array of Injury Types
                tq = "select item from piklist where fieldd = 'AI_INJUR.INJURYTYPE'"
                Try
                    ppsRepo_Cmd.CommandText = tq
                    da_ppsRepo.SelectCommand = ppsRepo_Cmd
                    da_ppsRepo.Fill(ds_ppsRepo, "injurytype")
                Catch ex As Exception

                End Try
                If ds_ppsRepo.Tables("injurytype").Rows.Count > 0 Then
                    ReDim AllInjuryType(ds_ppsRepo.Tables("injurytype").Rows.Count - 1)
                    For dog = 0 To ds_ppsRepo.Tables("injurytype").Rows.Count - 1
                        AllInjuryType(dog) = ds_ppsRepo.Tables("injurytype").Rows(dog)(0)
                        .ITCombo.Items.Add(AllInjuryType(dog))
                    Next
                Else
                    ReDim AllInjuryType(0)
                    AllInjuryType(0) = ""
                    .ITCombo.Items.Add("")
                End If
                .ITCombo.SelectedIndex = 0

                '* Populate array of Injury Severities
                tq = "select item from piklist where fieldd = 'AI_INJUR.SEVERITY'"
                Try
                    ppsRepo_Cmd.CommandText = tq
                    da_ppsRepo.SelectCommand = ppsRepo_Cmd
                    da_ppsRepo.Fill(ds_ppsRepo, "severity")
                Catch ex As Exception

                End Try
                If ds_ppsRepo.Tables("severity").Rows.Count > 0 Then
                    ReDim AllSeverity(ds_ppsRepo.Tables("severity").Rows.Count - 1)
                    For dog = 0 To ds_ppsRepo.Tables("severity").Rows.Count - 1
                        AllSeverity(dog) = ds_ppsRepo.Tables("severity").Rows(dog)(0)
                        .SevCombo.Items.Add(AllSeverity(dog))
                    Next
                Else
                    ReDim AllSeverity(0)
                    AllSeverity(0) = ""
                    .SevCombo.Items.Add("")
                End If
                .SevCombo.SelectedIndex = 0

                '* Populate array of Aggressors
                If permitted("AI", "SELECT") Then
                    tq = "select distinct agglast, aggfirst from ai"
                    Try
                        ppsRepo_Cmd.CommandText = tq
                        da_ppsRepo.SelectCommand = ppsRepo_Cmd
                        da_ppsRepo.Fill(ds_ppsRepo, "ai")
                    Catch ex As Exception

                    End Try
                    If ds_ppsRepo.Tables("ai").Rows.Count > 0 Then
                        ReDim AllAgg(ds_ppsRepo.Tables("ai").Rows.Count - 1)
                        For dog = 0 To ds_ppsRepo.Tables("ai").Rows.Count - 1
                            AllAgg(dog).AggressorFull = ds_ppsRepo.Tables("ai").Rows(dog)(1).Trim + " " + ds_ppsRepo.Tables("ai").Rows(dog)(0).trim
                            AllAgg(dog).AggressorFirst = ds_ppsRepo.Tables("ai").Rows(dog)(1).Trim
                            AllAgg(dog).AggressorLast = ds_ppsRepo.Tables("ai").Rows(dog)(0).Trim
                            .AggCombo.Items.Add(AllAgg(dog).AggressorFull)
                        Next
                    Else
                        ReDim AllAgg(0)
                        AllAgg(0).AggressorFull = ""
                        AllAgg(0).AggressorFirst = ""
                        AllAgg(0).AggressorLast = ""
                        .AggCombo.Items.Add("")
                    End If
                    .AggCombo.SelectedIndex = 0
                End If

                .Check1.Visible = True
                .Check2.Visible = True
                .Check3.Visible = True
                .Check4.Visible = True
                .Check5.Visible = True
                .Check6.Visible = True
                .Check1.Enabled = True
                .Check2.Enabled = True
                .Check3.Enabled = True
                .Check4.Enabled = True
                .Check5.Enabled = True
                .Check6.Enabled = True
            Else
                .Check1.Visible = False
                .Check2.Visible = False
                .Check3.Visible = False
                .Check4.Visible = False
                .Check5.Visible = False
                .Check6.Visible = False
                .Check1.Enabled = False
                .Check2.Enabled = False
                .Check3.Enabled = False
                .Check4.Enabled = False
                .Check5.Enabled = False
                .Check6.Enabled = False
            End If
            If SelectorArray(0).byEventLog Then
                Dim cat As Integer
                '* load combo boxes
                tq = "SELECT DISTINCT RTRIM(staff.llast)+', '+RTRIM(staff.ffirst)+staff.middle, staff.staff_key from eventlog join staff on eventlog.auth_key=staff.staff_key "
                Try
                    ppsRepo_Cmd.CommandText = tq
                    da_ppsRepo.SelectCommand = ppsRepo_Cmd
                    da_ppsRepo.Fill(ds_ppsRepo, "author")
                Catch ex As Exception

                End Try
                If ds_ppsRepo.Tables("author").Rows.Count > 0 Then
                    ReDim AuthoRay(ds_ppsRepo.Tables("author").Rows.Count - 1)
                    For cat = 0 To ds_ppsRepo.Tables("author").Rows.Count - 1
                        AuthoRay(cat).Staff = ds_ppsRepo.Tables("author").Rows(cat)(0)
                        AuthoRay(cat).StaffKey = ds_ppsRepo.Tables("author").Rows(cat)(1)
                    Next
                Else
                    ReDim AuthoRay(0)
                    AuthoRay(0).Staff = ""
                    AuthoRay(0).StaffKey = -9
                End If
                tq = "SELECT DISTINCT category from eventlog "
                Try
                    ppsRepo_Cmd.CommandText = tq
                    da_ppsRepo.SelectCommand = ppsRepo_Cmd
                    da_ppsRepo.Fill(ds_ppsRepo, "category")
                Catch ex As Exception

                End Try
                If ds_ppsRepo.Tables("category").Rows.Count > 0 Then
                    ReDim CategoRay(ds_ppsRepo.Tables("category").Rows.Count - 1)
                    For cat = 0 To ds_ppsRepo.Tables("category").Rows.Count - 1
                        CategoRay(cat) = ds_ppsRepo.Tables("category").Rows(cat)(0)
                    Next
                End If
                tq = "SELECT DISTINCT discipline from eventlog "
                Try
                    ppsRepo_Cmd.CommandText = tq
                    da_ppsRepo.SelectCommand = ppsRepo_Cmd
                    da_ppsRepo.Fill(ds_ppsRepo, "discipline")
                Catch ex As Exception

                End Try
                If ds_ppsRepo.Tables("discipline").Rows.Count > 0 Then
                    ReDim DiscipRay(ds_ppsRepo.Tables("discipline").Rows.Count - 1)
                    For cat = 0 To ds_ppsRepo.Tables("discipline").Rows.Count - 1
                        DiscipRay(cat) = ds_ppsRepo.Tables("discipline").Rows(cat)(0)
                    Next
                End If
                .Check1.Text = "Select Events for Author"
                .Check2.Text = "Select Events for Category"
                .Check3.Text = "Select Events for Discipline"
                '.LUCombo.RowSource = "authoray"
                For cat = 0 To AuthoRay.GetUpperBound(0)
                    .LuCombo.Items.Add(AuthoRay(cat))
                Next
                '.NatCombo.RowSource = "categoray"
                For cat = 0 To CategoRay.GetUpperBound(0)
                    .NatCombo.Items.Add(CategoRay(cat))
                Next
                '.PlCombo.RowSource = "discipray"
                For cat = 0 To DiscipRay.GetUpperBound(0)
                    .PlCombo.Items.Add(DiscipRay(cat))
                Next
                PlComboRowSource = "DiscipRay"
                '.LUCombo.RowSourceType = 5
                '.NatCombo.RowSourceType = 5
                '.PlCombo.RowSourceType = 5
                '.LUCombo.requery()
                '.NatCombo.requery()
                '.PlCombo.requery()
                '.Refresh()
                .Check1.Visible = True
                .Check2.Visible = True
                .Check3.Visible = True
                .Check4.Visible = False
                .Check5.Visible = False
                .Check6.Visible = False
                .Check1.Enabled = True
                .Check2.Enabled = True
                .Check3.Enabled = True
                .Check4.Enabled = False
                .Check5.Enabled = False
                .Check6.Enabled = False
            End If
            '* if for Assessments
            If SelectorArray(0).byAssessments Then
                Dim mouse As Integer
                .SelObj.Items.Clear()
                For mouse = 0 To allAssess.GetUpperBound(0)
                    .SelObj.Items.Add(allAssess(mouse))
                Next
                .SelObj.SelectedIndex = 0
                .ProgBox.Items.Add("Data Sheet")
                .ProgBox.Items.Add("Print Final Results")
                .ProgBox.SelectedIndex = 0
                .ProgBox.Visible = True
                .ProgBox.Enabled = True
                .Label12.Text = "Format"
                .Label12.Visible = True
                .ObjBox.Items.Add("All Assessments")
                .ObjBox.Items.Add("One Assessment")
                .ObjBox.SelectedIndex = 0
                .ObjBox.Visible = True
                .ObjBox.Enabled = True
                If ReferToOne.Trim = "One Person" Or ReferToOne.Trim = "Other Person" Then
                    .CliBox.Items.Add(openfirst.Trim + (" " + openmiddle).Trim + " " + openlast.Trim)
                    .CliBox.Items.Add("Other " + ReferToCli.Trim)
                    .CliBox.Items.Add("All People")
                    .CliBox.Items.Add("Assessment Library")
                Else
                    .CliBox.Items.Add(openfirst.Trim + (" " + openmiddle).Trim + " " + openlast.Trim)
                    .CliBox.Items.Add("Other " + ReferToCli.Trim)
                    .CliBox.Items.Add("All " + mkplural(ReferToCli).Trim)
                    .CliBox.Items.Add("Assessment Library")
                End If
                .Label7.Text = "Assessment"
                .Label7.Visible = True
                .Label8.Visible = False
            End If

            '* if for Date
            If SelectorArray(0).byDate Or SelectorArray(0).BetweenStaysDte Then
                .Label2.Visible = True
                .Label2.Text = "Date "
                .DateFrom.Visible = True
                .DateFrom.Enabled = True
                .DateFrom.Value = Now
            End If
            '* if for date range
            If SelectorArray(0).byDateRange Then
                .Label2.Visible = True
                .Label2.Text = "Date Range"
                .DateFrom.Visible = True
                .DateFrom.Enabled = True
                .Label3.Visible = True
                .DateTo.Visible = True
                .DateTo.Enabled = True
                If Not FromEventLog Then 'Type("eventlogform") = "O" Then
                    If SelectorArray(0).DefaultDateRange.Trim = "Last Six Months" Then
                        .DateFrom.Value = DateAdd(DateInterval.Month, -6, DateAdd(DateInterval.Day, 1, Now)) 'gomonth(date()-day(date())+1,-6))
                        .DateTo.Value = DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now) 'dtoc(date()-day(date()))
                    Else
                        If SelectorArray(0).DefaultDateRange.Trim = "All of Last Month" Then
                            .DateFrom.Value = DateAdd(DateInterval.Month, -1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now)) 'dtoc(gomonth(date()-day(date())+1,-1))
                            .DateTo.Value = DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now) 'dtoc(date()-day(date()))
                        Else
                            If SelectorArray(0).DefaultDateRange.Trim = "All of Next Month" Then
                                .DateFrom.Value = DateAdd(DateInterval.Month, 1, DateAdd(DateInterval.Day, 1, DateAdd(DateInterval.Day, DatePart(DateInterval.Day, Now) * -1, Now))) 'dtoc(gomonth(date()-day(date())+1,1))
                                '.DateTo.Value = dtoc(ctod(.DateFrom.Value) + 35 - Day(ctod(.DateFrom.Value) + 35))
                                .DateTo.Value = DateAdd(DateInterval.Day, -1, DateAdd(DateInterval.Month, 1, .DateFrom.Value))
                            Else
                                If SelectorArray(0).DefaultDateRange.Trim.ToLower.Substring(7, 9) = "number of" Then ' lower(substr(trim(.selectorarray[6]),8,9)) = "number of"
                                    If SelectorArray(0).DefaultDateRange.Trim.ToLower.Substring(17, 4) = "days" Then 'lower(substr(trim(.selectorarray[6]),18,4)) = "days"
                                        .DateFrom.Value = DateAdd(DateInterval.Day, SelectorArray(0).DateRangeQty * -1, Now) 'dtoc(date()-.selectorarray[7])
                                        .DateTo.Value = Now 'dtoc(date())
                                    Else
                                        If SelectorArray(0).DefaultDateRange.Trim.ToLower.Substring(17, 5) = "weeks" Then 'lower(substr(trim(.selectorarray[6]),18,5)) = "weeks"
                                            .DateFrom.Value = DateAdd(DateInterval.Day, (SelectorArray(0).DateRangeQty * 7) * -1, Now) 'dtoc(date()-(.selectorarray[7]*7))
                                            .DateTo.Value = Now 'dtoc(date())
                                        Else
                                            If SelectorArray(0).DefaultDateRange.Trim.ToLower.Substring(17, 6) = "months" Then 'lower(substr(trim(.selectorarray[6]),18,6)) = "months"
                                                .DateFrom.Value = DateAdd(DateInterval.Month, SelectorArray(0).DateRangeQty * -1, Now) 'dtoc(gomonth(date(),-.selectorarray[7]))
                                                .DateTo.Value = Now 'dtoc(date())
                                            Else
                                                .DateFrom.Value = #1/1/1900# 'dtoc({})
                                                .DateTo.Value = #1/1/1900# 'dtoc({})
                                            End If
                                        End If
                                    End If
                                Else
                                    If SelectorArray(0).DefaultDateRange.Trim = "All History" Then
                                        .DateFrom.Value = #1/1/1900# 'dtoc({})
                                        .DateTo.Value = Now 'dtoc(date())
                                    Else
                                        If SelectorArray(0).DefaultDateRange.Trim = "All Future" Then
                                            .DateFrom.Value = Now 'dtoc(date())
                                            .DateTo.Value = #1/1/1900# 'dtoc({})
                                        Else
                                            .DateFrom.Value = #1/1/1900# 'dtoc({})
                                            .DateTo.Value = #1/1/1900# 'dtoc({})
                                        End If
                                    End If
                                End If
                            End If
                        End If
                    End If
                End If
            End If
            If SelectorArray(0).byPlanFolder Then
                PopulatePlans()
                .CliText.Visible = True
                .CliText.Text = ReferToCli
                .CliBox.Visible = True
                .CliBox.Enabled = False
                .CliBox.Text = "one " + ReferToCli
                Dim cap4 As String = "Select "
                .Label4.Text = cap4 + ReferToCli
                .Label4.Visible = True
                .SelCli.Visible = True
                .SelCli.Enabled = True
                .PlanCombo.Visible = True
                .PlanCombo.Enabled = True
                '.PlanCombo.rowsource = ".allplanfolders"
                Dim dino As Integer
                For dino = 0 To AllPlanFolders.GetUpperBound(0)
                    .PlanCombo.Items.Add(AllPlanFolders(dino).Effective)
                Next
                .PlanCombo.SelectedIndex = 0
                If "" <> AllPlanFolders(0).strEffective Then
                    'do while allplanfolders[1,3]>date()+30  and  alen(.allplanfolders,1)>.plancombo.listindex
                    Do While AllPlanFolders(0).Effective > DateAdd(DateInterval.Day, 30, Now) And AllPlanFolders.GetUpperBound(0) > .PlanCombo.SelectedIndex
                        .PlanCombo.SelectedIndex = .PlanCombo.SelectedIndex + 1
                    Loop 'enddo()
                End If
                .Label7.Text = "Plan Folder"
                .Label7.Visible = True
                PlanKey = AllPlanFolders(.PlanCombo.SelectedIndex).PlanKey
                PlanEffective = AllPlanFolders(.PlanCombo.SelectedIndex).Effective
                GetRevisions()
            End If
            If SelectorArray(0).byServObj Then
                If RptName.ToLower = "service notes summary" Then
                    .Label7.Text = "Service Note"
                    .Label8.Text = "Select Note"
                    .ObjBox.Enabled = True
                    tq = "select distinct objno, title from servobj"
                    Dim horse As Integer
                    Try
                        ppsRepo_Cmd.CommandText = tq
                        da_ppsRepo.SelectCommand = ppsRepo_Cmd
                        da_ppsRepo.Fill(ds_ppsRepo, "servobj")
                    Catch ex As Exception

                    End Try
                    If ds_ppsRepo.Tables("servobj").Rows.Count > 0 Then
                        ReDim AllServices(ds_ppsRepo.Tables("servobj").Rows.Count - 1)
                        For horse = 0 To ds_ppsRepo.Tables("servobj").Rows.Count - 1
                            AllServices(horse) = ds_ppsRepo.Tables("servobj").Rows(horse)(0).Trim + ":" + ds_ppsRepo.Tables("servobj").Rows(horse)(1).Trim
                        Next
                    Else
                        ReDim AllServices(0)
                        AllServices(0) = ""
                    End If
                    '.SelObj.rowsource = '.allservices'
                    '.SelObj.requery()
                    .ObjBox.Items.Add("All Notes")
                    .ObjBox.Items.Add("One Note")
                    .SelObj.Items.Clear()
                    For horse = 0 To AllServices.GetUpperBound(0)
                        .SelObj.Items.Add(AllServices(horse))
                    Next
                Else
                    If glCustomCalif And _
                    RptName.ToLower.Trim = "training objective listing (word)" Or _
                    RptName.ToLower.Trim = "objectives report (word)" Or _
                    RptName.ToLower.Trim = "progress notes (word)" Then
                        .ObjBox.Items.Add("All Objectives")
                        .ObjBox.Items.Add("One Objective")
                        .ObjBox.Items.Add("Selected Objectives")
                        .ObjBox.Items.Add("Previously Generated")
                    Else
                        .ObjBox.Items.Add("All Objectives")
                        .ObjBox.Items.Add("One Objective")
                        .ObjBox.Items.Add("Selected Objectives")
                    End If
                End If
                If RptName.ToLower.Trim = "progress notes" Or RptName.ToLower.Trim.IndexOf("progress notes (") >= 0 Then
                    .Check7.Checked = False
                    .Check7.Text = "Even if already printed"
                    .Check7.Visible = True
                End If
                .Label7.Visible = True
                .SelObj.Enabled = False
                .ObjBox.Visible = True
                .SelObj.Visible = False
                .Label8.Visible = False
                '.ObjBox.rowsource = ObjSelList
                .ObjBox.SelectedIndex = 0
            End If
            '* if for Location
            If SelectorArray(0).byLocation Then
                If Proc2Run.ToUpper.Trim = "DAILYLOC" Then
                    tq = "select item from piklist where fieldd = 'SCHEDULE.LOCATION'"
                Else
                    tq = "select item from piklist where fieldd = 'STAFF.LOCATION'"
                End If
                Try
                    ppsRepo_Cmd.CommandText = tq
                    da_ppsRepo.SelectCommand = ppsRepo_Cmd
                    da_ppsRepo.Fill(ds_ppsRepo, "location")
                Catch ex As Exception

                End Try
                Dim lion As Integer
                If ds_ppsRepo.Tables("location").Rows.Count > 0 Then 'Not oList.eof Then
                    ReDim AllLocation(ds_ppsRepo.Tables("location").Rows.Count)
                    AllLocation(0) = "All Locations"
                    For lion = 0 To ds_ppsRepo.Tables("location").Rows.Count - 1
                        AllLocation(lion + 1) = ds_ppsRepo.Tables("location").Rows(lion)(0)
                    Next
                Else
                    ReDim AllLocation(0)
                    AllLocation(0) = "All Locations"
                End If
                For lion = 0 To AllLocation.GetUpperBound(0)
                    .LoCombo.Items.Add(AllLocation(lion))
                Next
                .LoCombo.SelectedIndex = 0
                .LoCombo.Visible = True
                .LoCombo.Enabled = True
                .Label5.Visible = True
            End If
            '* if for STAFF or mulitple STAFF
            If SelectorArray(0).byStaff Then
                .StaffTxt.Visible = True
                .StaffBox.Visible = True
                .StaffBox.Enabled = True
                If 0 < userstafky Then
                    .StaffBox.Items.Add(userfirst.Trim + (" " + usermiddle).Trim + " " + userlast.Trim)
                    .StaffBox.Items.Add("Other Staff")
                    .StaffBox.Items.Add("All Staff")
                Else
                    .StaffBox.Items.Add("All Staff")
                    .StaffBox.Items.Add("One Staff")
                    .SelStaff.Enabled = False
                    .SelStaff.Visible = False
                    .Label6.Visible = False
                End If
                .StaffBox.SelectedIndex = 0
                If userstafky > 0 Then
                    Dim cat As Integer
                    For cat = 0 To allStaff.GetUpperBound(0)
                        If allStaff(cat).StaffKey = userstafky Then
                            .SelStaff.SelectedIndex = cat
                            Exit For
                        End If
                    Next
                    '.SelStaff.SelectedIndex = asubscript(allStaff, ascan(allStaff, userstafky), 1)
                End If
            End If

            '* 12 if report for specific day of the week
            '*if .selectorarray[12]
            '*endif

            If SelectorArray(0).BetweenStaysDte Then
            End If
            If SelectorArray(0).byDomain Then
                .Label9.Visible = True
                .Label9.Text = "Domain"
                .DomBox.Visible = True
                .DomBox.Enabled = True
                .DomBox.Items.Add("All Domains")
                .DomBox.Items.Add("One Domain")
                .DomBox.SelectedIndex = 0
                FillProgLibrary()
            End If

            If SelectorArray(0).byCategory Then
                .Label10.Visible = True
                .KeyBox.Visible = True
                .KeyBox.Enabled = True
                .KeyBox.Items.Add("All Keywords")
                .KeyBox.Items.Add("One Keyword")
                .KeyBox.SelectedIndex = 0
                .KeyText.Visible = False
                .KeyText.Enabled = False
            End If
            If SelectorArray(0).byLibItems Then
                .Label10.Visible = True
                .Label10.Text = "Tables"
                .KeyBox.Visible = True
                .KeyBox.Enabled = True
                .KeyBox.Items.Add("All Tables")
                .KeyBox.Items.Add("One Table")
                .KeyBox.SelectedIndex = 0
                .KeyText.Visible = False
                .KeyText.Enabled = False
            End If
            If SelectorArray(0).byPrograms Then
                .Label12.Visible = True
                .ProgBox.Visible = True
                .ProgBox.Enabled = True
                .ProgBox.Items.Add("All Programs")
                .ProgBox.Items.Add("One Program")
                .ProgBox.SelectedIndex = 0
            End If
            If SelectorArray(0).FillDates Then
                .Check7.Visible = True
                .Check7.Enabled = True
                .Check8.Visible = True
                .Check8.Enabled = True
            End If
            If SelectorArray(0).byAudit Then
                .Check1.Enabled = True
                .Check2.Enabled = True
                .Check3.Enabled = True
                .Check1.Visible = True
                .Check1.Text = "Show Entries for User Name"
                .Check2.Visible = True
                .Check2.Text = "Show Entries for Command Type"
                .Check3.Visible = True
                .Check3.Text = "Show Entries for Table Name"
                Dim gotit As Boolean = True
                If odbcdatabase.ToUpper.Trim = "LEARN" Then
                    tq = "select distinct LoginName from Audit order by LoginName"
                Else
                    tq = "select distinct LoginName from master.[dbo].Audit order by LoginName"
                End If
                Try
                    ppsRepo_Cmd.CommandText = tq
                    da_ppsRepo.SelectCommand = ppsRepo_Cmd
                    da_ppsRepo.Fill(ds_ppsRepo, "audit")
                Catch ex As Exception
                    gotit = False
                    MsgBox("Please run Update Audit Trail from the Utilities - Data Management menu", MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                End Try
                Dim zebra As Integer
                If ds_ppsRepo.Tables("audit").Rows.Count > 0 Then '"" = elog And Not oList.eof Then
                    ReDim UserNames(ds_ppsRepo.Tables("audit").Rows.Count - 1)
                    For zebra = 0 To ds_ppsRepo.Tables("audit").Rows.Count - 1
                        UserNames(zebra) = ds_ppsRepo.Tables("audit").Rows(zebra)(0).Trim
                    Next
                Else
                    ReDim UserNames(0)
                    UserNames(0) = ""
                End If
                For zebra = 0 To UserNames.GetUpperBound(0)
                    .LuCombo.Items.Add(UserNames(zebra))
                Next
                .LuCombo.Visible = True
                .LuCombo.Enabled = True
                ReDim CommandTypes(3)
                CommandTypes(0) = "SELECT"
                CommandTypes(1) = "INSERT"
                CommandTypes(2) = "UPDATE"
                CommandTypes(3) = "DELETE"
                Dim frog As Integer
                For frog = 0 To CommandTypes.GetUpperBound(0)
                    .NatCombo.Items.Add(CommandTypes(frog))
                Next
                .NatCombo.Visible = True
                .NatCombo.Enabled = True
                For frog = 0 To RptTblNames.GetUpperBound(0)
                    .PlCombo.Items.Add(RptTblNames(frog))
                Next
                PlComboRowSource = "RptTblNames"
                .PlCombo.Visible = True
                .PlCombo.Enabled = True
            End If
            If SelectorArray(0).SignDocument Then
            End If
            'if vartype(dacliwind) == "O"
            '            dacliwind.visible = False
            '        End If
            .Check9.Checked = listoldcli
            ReDim SelectedObjArray(0)
            SelectedObjArray(0).Title = ""
            SelectedObjArray(0).ObjNo = ""
            SelectedObjArray(0).Key = 0
            If RptName = "Face Sheet" Then
                .Label15.Visible = False
                .Label17.Visible = False
                .addCondition.Visible = False
                .Command1.Visible = False
            End If
            If "" = Query2Run.Trim Then
                .Command1.Visible = False
            End If
            If Query2Run.ToLower.IndexOf("exec") >= 0 Then
                .Command1.Enabled = False
            Else
                .Command1.Enabled = True
            End If
            Label12Top = .Label12.Top
        End With 'oReportScreen

    End Sub

    Public Sub PopulatePlans()
        Dim tq As String
        Dim rat As Integer
        Dim dt As Date
        With oReportScreen
            ReDim AllPlanFolders(0)
            AllPlanFolders(0).strEffective = ""
            AllPlanFolders(0).PlanKey = 0
            AllPlanFolders(0).Effective = #1/1/1900#
            AllPlanFolders(0).PlanKey = 0
            AllPlanFolders(0).Plan = Nothing
            If ClientKey <= 0 Or (Not permitted("PLANS", "SELECT")) And Not UserIsSysAdmin Then
                PlanKey = 0
                PlanEffective = #1/1/1900#
            Else
                '* Populate array of Plan Folders
                tq = "select effective, meet_time, plan_key, planfile from plans where plans.client_key = " + ClientKey.ToString.Trim + " order by effective desc"
                Try
                    ppsRepo_Cmd.CommandText = tq
                    da_ppsRepo.SelectCommand = ppsRepo_Cmd
                    da_ppsRepo.Fill(ds_ppsRepo, "plans")
                Catch ex As Exception

                End Try
                If ds_ppsRepo.Tables("plans").Rows.Count > 0 Then
                    ReDim AllPlanFolders(ds_ppsRepo.Tables("plans").Rows.Count - 1)
                    For rat = 0 To ds_ppsRepo.Tables("plans").Rows.Count - 1
                        dt = ds_ppsRepo.Tables("plans").Rows(rat)(0)
                        AllPlanFolders(rat).strEffective = GetMonthName(dt) + " " + DatePart(DateInterval.Day, dt).ToString.Trim + ", " + DatePart(DateInterval.Year, dt).ToString.Trim
                        AllPlanFolders(rat).MeetTime = ds_ppsRepo.Tables("plans").Rows(rat)(1)
                        AllPlanFolders(rat).Effective = ds_ppsRepo.Tables("plans").Rows(rat)(0)
                        AllPlanFolders(rat).PlanKey = ds_ppsRepo.Tables("plans").Rows(rat)(2)
                        'If oList.fields("planfile").actualsize <= 0 Then
                        '    .allplanfolders[z,5]=false
                        'Else
                        '    oStream = CreateObject("adodb.stream")
                        '    oStream.type = 1
                        '    oStream.Open()
                        '    oStream.Write(oList.fields("planfile"))
                        '    .allplanfolders[z,5]=oStream.Size>0
                        '    oStream.Close()
                        '    oStream = ""
                        'End If
                        AllPlanFolders(rat).Plan = ds_ppsRepo.Tables("plans").Rows(rat)(3)
                    Next
                    PlanKey = AllPlanFolders(0).PlanKey
                    PlanEffective = AllPlanFolders(0).Effective '.allplanfolders[1,3]
                Else
                    PlanKey = 0
                    PlanEffective = #1/1/1900#
                    ReDim AllPlanFolders(0)
                    AllPlanFolders(0).strEffective = ""
                    AllPlanFolders(0).PlanKey = 0
                    AllPlanFolders(0).Effective = #1/1/1900#
                    AllPlanFolders(0).PlanKey = 0
                    AllPlanFolders(0).Plan = Nothing
                End If
                For rat = 0 To AllPlanFolders.GetUpperBound(0)
                    .PlanCombo.Items.Add(AllPlanFolders(rat).Effective)
                Next
                .PlanCombo.SelectedIndex = 0
                GetRevisions()
            End If
        End With

    End Sub
    Public Sub GetRevisions()
        Dim tq As String
        Dim rat As Integer
        If oReportScreen.PlanCombo.Items.Count = 0 Then
            PlanKey = 0
        End If
        With oReportScreen
            ReDim ThisPlanRevisions(0)
            ThisPlanRevisions(0).strDate = "<generate new plan>"
            ThisPlanRevisions(0).DocType = ""
            ThisPlanRevisions(0).RepoType = ""
            ThisPlanRevisions(0).DocumentKey = 0
            If .PlanCombo.Items.Count > 0 Then
                PlanKey = AllPlanFolders(.PlanCombo.SelectedIndex).PlanKey
            End If
            If PlanKey = 0 Then
                tq = "SELECT DOCTYPE, DDATE, REPOTYPE, DOCUMENT_KEY FROM SIGNEDDOCS WHERE (REPOTYPE='" + Proc2Run.Substring(0, 25) + "' OR RTRIM(REPOTYPE)='') AND CLIENT_KEY=" + openclikey.ToString.Trim
            Else
                tq = "SELECT DOCTYPE, DDATE, REPOTYPE, DOCUMENT_KEY FROM SIGNEDDOCS WHERE (REPOTYPE='" + Proc2Run.Substring(0, 25) + "' OR RTRIM(REPOTYPE)='') AND PLAN_KEY=" + PlanKey.ToString.Trim
            End If
            Try
                ppsRepo_Cmd.CommandText = tq
                da_ppsRepo.SelectCommand = ppsRepo_Cmd
                da_ppsRepo.Fill(ds_ppsRepo, "signeddocs")
            Catch ex As Exception

            End Try
            RevCount = 0
            If ds_ppsRepo.Tables("signeddocs").Rows.Count > 0 Then
                ReDim Preserve ThisPlanRevisions(ds_ppsRepo.Tables("signeddocs").Rows.Count)
                For rat = 0 To ds_ppsRepo.Tables("signeddocs").Rows.Count - 1 'Do While  not oSignedDocs.eof
                    ThisPlanRevisions(rat + 1).strDate = ds_ppsRepo.Tables("signeddocs").Rows(rat)(1).ToString
                    ThisPlanRevisions(rat + 1).DocType = ds_ppsRepo.Tables("signeddocs").Rows(rat)(0)
                    ThisPlanRevisions(rat + 1).RepoType = ds_ppsRepo.Tables("signeddocs").Rows(rat)(2)
                    ThisPlanRevisions(rat + 1).DocumentKey = ds_ppsRepo.Tables("signeddocs").Rows(rat)(3)
                    RevCount = RevCount + 1
                Next
            End If
            For rat = 0 To ThisPlanRevisions.GetUpperBound(0)
                .RevisionCombo.Items.Add(ThisPlanRevisions(rat).strDate)
            Next
            If RevCount = 0 Then
                .RevisionCombo.Visible = False
                .Label8.Visible = False
            Else
                .RevisionCombo.Visible = True
                .Label8.Text = "Plan Choices"
                .Label8.Visible = True
                .RevisionCombo.SelectedIndex = 1
            End If
            .RevisionCombo.Items.Clear()
            For rat = 0 To ThisPlanRevisions.GetUpperBound(0)
                .RevisionCombo.Items.Add(ThisPlanRevisions(rat).strDate)
            Next
        End With

    End Sub
    Public Sub FillProgLibrary()
        Dim holdsource, wc, tq As String
        With oReportScreen
            If permitted("PROGLIB", "SELECT") Then
                wc = ""
                If .DomBox.SelectedIndex >= 0 And .SelDom.SelectedIndex >= 0 Then
                    wc = " WHERE rtrim(proglib.domainn)='" + alldomain(.SelDom.SelectedIndex) + "'"
                End If
                If .KeyBox.SelectedIndex >= 0 And "" <> .KeyText.Text Then
                    If "" <> wc Then
                        wc = wc + " AND "
                    Else
                        wc = wc + " WHERE "
                    End If
                    wc = wc + "proglib.keyword LIKE '%" + .KeyText.Text.Trim + "%'"
                End If
                tq = "select progdesc, program_key from proglib" + wc + " order by progdesc"
                Try
                    ppsRepo_Cmd.CommandText = tq
                    da_ppsRepo.SelectCommand = ppsRepo_Cmd
                    da_ppsRepo.Fill(ds_ppsRepo, "progdomn")
                Catch ex As Exception

                End Try
                Dim z As Integer = 1
                If ds_ppsRepo.Tables("progdomn").Rows.Count > 0 Then
                    ReDim ProgLib(ds_ppsRepo.Tables("progdomn").Rows.Count - 1)
                    For z = 0 To ds_ppsRepo.Tables("progdomn").Rows.Count - 1
                        ProgLib(z).Description = ds_ppsRepo.Tables("progdomn").Rows(z)(0)
                        ProgLib(z).ProgramKey = ds_ppsRepo.Tables("progdomn").Rows(z)(1)
                    Next
                Else
                    ReDim ProgLib(0)
                    ProgLib(0).Description = ""
                    ProgLib(0).ProgramKey = 0
                End If
                .SelProg.Items.Clear()
                For z = 0 To ProgLib.GetUpperBound(0)
                    .SelProg.Items.Add(ProgLib(z).Description)
                Next
            End If
        End With

    End Sub
    Public Sub RedimensionAllObj()
        Dim tq As String = "select objno, progtitle, obj_key from objectiv where objectiv.is_current=1 and objectiv.client_key = " + ClientKey.ToString.Trim + " order by objectiv.objno,objectiv.progtitle"
        StrToFile(tq, "sql.log", eIOtype.Append, True)
        Dim da_oList As New OdbcDataAdapter
        Dim ds_oList As New DataSet
        Dim oList_Connection As New OdbcConnection(strconn)
        Dim oList_Cmd As OdbcCommand
        Dim z As Integer
        Try
            oList_Connection.Open()
            oList_Cmd = oList_Connection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection for objective table" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Try
            oList_Cmd.CommandText = tq
            da_oList.SelectCommand = oList_Cmd
            da_oList.Fill(ds_oList, "objectiv")
        Catch ex As Exception
            MsgBox("Error executing:  " + tq.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            ReDim AllObj(0)
            AllObj(0).Title = "<no objectives found>"
            AllObj(0).ObjNo = ""
            AllObj(0).Program = ""
            AllObj(0).Key = 0
        End Try
        If ds_oList.Tables(0).Rows.Count > 0 Then
            ReDim AllObj(ds_oList.Tables(0).Rows.Count - 1)
            For z = 0 To ds_oList.Tables(0).Rows.Count - 1
                AllObj(z).Title = ds_oList.Tables(0).Rows(z)(0).Trim + " " + ds_oList.Tables(0).Rows(z)(1).trim
                AllObj(z).ObjNo = ds_oList.Tables(0).Rows(z)(0).trim
                AllObj(z).Program = ds_oList.Tables(0).Rows(z)(1).trim
                AllObj(z).Key = ds_oList.Tables(0).Rows(z)(2)
                AllObj(z).Table = "OBJECTIV"
                AllObj(z).KeyName = "obj_key"
            Next
        Else
            ReDim AllObj(0)
            AllObj(0).Title = "<no objectives found>"
            AllObj(0).ObjNo = ""
            AllObj(0).Program = ""
            AllObj(0).Key = 0
        End If
        If glCustomCalif And _
        (Proc2Run.ToUpper.Trim = "OBJMAIN" Or _
        Proc2Run.ToLower.Trim = "objrptword" Or _
        Proc2Run.ToUpper.Trim = "OBJLIST2") Then
            tq = "select btargets.objno, rtrim(bhvplans.title)+' ('+rtrim(btargets.type)+')' as title, btargets.btarget_key from btargets join bhvplans on btargets.bhvpln_key=bhvplans.bhvpln_key where is_current=1 and btargets.client_key = "
            tq = tq + ClientKey.ToString.Trim + " order by btargets.objno,bhvplans.title,btargets.type"
            Try
                oList_Cmd.CommandText = tq
                da_oList.SelectCommand = oList_Cmd
                da_oList.Fill(ds_oList, "btargets")
            Catch ex As Exception
                MsgBox("Error executing:  " + tq.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            Dim AllObjKtr As Integer
            If ds_oList.Tables("btargets").Rows.Count > 0 Then
                If AllObj(0).Title = "<no objectives found>" Then
                    ReDim AllObj(ds_oList.Tables("btargets").Rows.Count - 1)
                    AllObjKtr = 0
                Else
                    AllObjKtr = AllObj.GetUpperBound(0) + 1
                    ReDim Preserve AllObj(AllObj.GetUpperBound(0) + ds_oList.Tables("btargets").Rows.Count - 1)
                End If
                For z = 0 To ds_oList.Tables("btargets").Rows.Count - 1
                    AllObj(AllObjKtr).Title = ds_oList.Tables("btargets").Rows(z)(0).Trim + " " + ds_oList.Tables("btargets").Rows(z)(1).trim
                    AllObj(AllObjKtr).ObjNo = ds_oList.Tables("btargets").Rows(z)(0)
                    AllObj(AllObjKtr).Program = ds_oList.Tables("btargets").Rows(z)(1)
                    AllObj(AllObjKtr).Key = ds_oList.Tables("btargets").Rows(z)(2)
                    AllObj(AllObjKtr).Table = "BTARGETS"
                    AllObj(AllObjKtr).KeyName = "btarget_key"
                    AllObjKtr = AllObjKtr + 1
                Next
            End If
        End If
        If AllObj Is Nothing Then
            ReDim AllObj(0)
            AllObj(0).Title = "<no objectives found>"
            AllObj(0).ObjNo = ""
            AllObj(0).Program = ""
            AllObj(0).Key = 0
        End If
        oReportScreen.SelObj.Items.Clear()
        For z = 0 To AllObj.GetUpperBound(0)
            oReportScreen.SelObj.Items.Add(AllObj(z).Title)
        Next
        oReportScreen.SelObj.SelectedIndex = 0
        ds_oList.Clear()
        ds_oList.Dispose()
        da_oList.Dispose()
        Try
            oList_Connection.Close()
        Catch ex As Exception
            MsgBox("Error: Unable to close connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Close Connection")
        End Try

    End Sub
    Public Sub LoadReport()
        Dim tq As String

        Get_ppsRepo_Connection()

        'Add Green List here
        ' 0. reponame                                 
        ' 1. query2run                                                                                                                                                                                                                                                        
        ' 2. proc2do                                                                                                                  
        ' 3. procinfile                                                                                                               
        ' 4. repotype             
        ' 5. dbf2repo 
        ' 6. sl_cli 
        ' 7. sl_ai 
        ' 8. sl_assess 
        ' 9. sl_date 
        '10. sl_daterange 
        '11. sl_defdaterange           
        '12. sl_dtrangeqty 
        '13. sl_planf 
        '14. sl_sobj 
        '15. sl_location 
        '16. sl_domain 
        '17. sl_cats 
        '18. sl_libitems 
        '19. sl_pgms 
        '20. sl_filldates 
        '21. sl_staff 
        '22. nameofdatefield 
        '23. sl_bydayofweek 
        '24. sl_betweenstaysdte 
        '25. orderedby                                                                                                                                                                                                                                                        
        '26. canscreen 
        '27. canfile 
        '28. sl_audit 
        '29. templatedoc
        '30. templatefilename
        '31. whereclause

        tq = "select reponame, query2run, proc2do, procinfile, repotype, dbf2repo, sl_cli, sl_ai, sl_assess, sl_date, sl_daterange, "
        tq = tq + "sl_defdaterange, sl_dtrangeqty, sl_planf, sl_sobj, sl_location, sl_domain, sl_cats, sl_libitems, sl_pgms, sl_filldates, "
        tq = tq + "sl_staff, nameofdatefield, sl_bydayofweek, sl_betweenstaysdte, orderedby, canscreen, canfile, sl_audit,templatedoc,templatefilename,whereclause "
        tq = tq + "from ppsrepo where ppsrep_key = " + ppsrepno.ToString.Trim

        Try
            ppsRepo_Cmd.CommandText = tq
            da_ppsRepo.SelectCommand = ppsRepo_Cmd
            da_ppsRepo.Fill(ds_ppsRepo, "ppsRepo")
        Catch ex As Exception
            MsgBox("Error: Unable to access ppsRepo - " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select ppsRepo")
        End Try
        DBF2Repo = ds_ppsRepo.Tables(0).Rows(0)(5).trim
        RptName = UseCustTerms(ds_ppsRepo.Tables(0).Rows(0)(0).trim)
        Query2Run = ds_ppsRepo.Tables(0).Rows(0)(1).trim
        SaveQuery2Run = ds_ppsRepo.Tables(0).Rows(0)(1).trim
        Proc2Run = ds_ppsRepo.Tables(0).Rows(0)(2).trim
        ProcInFile = ds_ppsRepo.Tables(0).Rows(0)(3).trim
        RepoType = ds_ppsRepo.Tables(0).Rows(0)(4).trim
        NameOfDateField = ds_ppsRepo.Tables(0).Rows(0)(22).trim
        OrderedBy = ds_ppsRepo.Tables(0).Rows(0)(25).trim
        CanScreen = ds_ppsRepo.Tables(0).Rows(0)(26)
        CanFile = ds_ppsRepo.Tables(0).Rows(0)(27)
        WhereClause = ds_ppsRepo.Tables(0).Rows(0)(31)
        '*selectorarray is currently 20
        ' 6. sl_cli 
        ' 7. sl_ai 
        ' 8. sl_assess 
        ' 9. sl_date 
        '10. sl_daterange 
        '11. sl_defdaterange           
        '12. sl_dtrangeqty 
        '13. sl_planf 
        '14. sl_sobj 
        '15. sl_location 
        '16. sl_domain 
        '17. sl_cats 
        '18. sl_libitems 
        '19. sl_pgms 
        '20. sl_filldates 
        '21. sl_staff 
        '23. sl_bydayofweek 
        '24. sl_betweenstaysdte 
        SelectorArray(0).byClient = ds_ppsRepo.Tables(0).Rows(0)(6) 'oPpsrepo.fields("sl_cli").value
        SelectorArray(0).byAI = ds_ppsRepo.Tables(0).Rows(0)(7) 'oPpsrepo.fields("sl_ai").value
        SelectorArray(0).byAssessments = ds_ppsRepo.Tables(0).Rows(0)(8) 'oPpsrepo.fields("sl_assess").value
        SelectorArray(0).byDate = ds_ppsRepo.Tables(0).Rows(0)(9) 'oPpsrepo.fields("sl_date").value
        SelectorArray(0).byDateRange = ds_ppsRepo.Tables(0).Rows(0)(10) 'oPpsrepo.fields("sl_daterange").value
        SelectorArray(0).DefaultDateRange = ds_ppsRepo.Tables(0).Rows(0)(11) 'oPpsrepo.fields("sl_defdaterange").value
        SelectorArray(0).DateRangeQty = ds_ppsRepo.Tables(0).Rows(0)(12) 'oPpsrepo.fields("sl_dtrangeqty").value
        SelectorArray(0).byPlanFolder = ds_ppsRepo.Tables(0).Rows(0)(13) 'oPpsrepo.fields("sl_planf").value
        SelectorArray(0).byServObj = ds_ppsRepo.Tables(0).Rows(0)(14) 'oPpsrepo.fields("sl_sobj").value
        SelectorArray(0).byLocation = ds_ppsRepo.Tables(0).Rows(0)(15) 'oPpsrepo.fields("sl_location").value
        SelectorArray(0).byStaff = ds_ppsRepo.Tables(0).Rows(0)(21) 'oPpsrepo.fields("sl_staff").value
        SelectorArray(0).byDayOfWeek = ds_ppsRepo.Tables(0).Rows(0)(23) 'oPpsrepo.fields("sl_bydayofweek").value
        SelectorArray(0).BetweenStaysDte = ds_ppsRepo.Tables(0).Rows(0)(24) 'oPpsrepo.fields("sl_betweenstaysdte").value
        SelectorArray(0).byDomain = ds_ppsRepo.Tables(0).Rows(0)(16) 'oPpsrepo.fields("sl_domain").value
        SelectorArray(0).byCategory = ds_ppsRepo.Tables(0).Rows(0)(17) 'oPpsrepo.fields("sl_cats").value
        SelectorArray(0).byLibItems = ds_ppsRepo.Tables(0).Rows(0)(18) 'oPpsrepo.fields("sl_libitems").value
        SelectorArray(0).byPrograms = ds_ppsRepo.Tables(0).Rows(0)(19) 'oPpsrepo.fields("sl_pgms").value
        SelectorArray(0).FillDates = ds_ppsRepo.Tables(0).Rows(0)(20) 'oPpsrepo.fields("sl_filldates").value
        SelectorArray(0).byAudit = ds_ppsRepo.Tables(0).Rows(0)(28) 'oPpsrepo.fields("sl_audit").value
        tq = "select sl_signdoc from ppsrepo where ppsrep_key = " + ppsrepno.ToString.Trim
        Try
            ppsRepo_Cmd.CommandText = tq
            da_ppsRepo.SelectCommand = ppsRepo_Cmd
            da_ppsRepo.Fill(ds_ppsRepo, "ppsRepoCalif")
            SelectorArray(0).SignDocument = ds_ppsRepo.Tables("ppsRepoCalif").Rows(0)(0)
        Catch ex As Exception
            SelectorArray(0).SignDocument = False
        End Try
        tq = "select sl_event from ppsrepo where ppsrep_key = " + ppsrepno.ToString.Trim
        Try
            ppsRepo_Cmd.CommandText = tq
            da_ppsRepo.SelectCommand = ppsRepo_Cmd
            da_ppsRepo.Fill(ds_ppsRepo, "ppsRepoEvent")
            SelectorArray(0).byEventLog = ds_ppsRepo.Tables("ppsRepoEvent").Rows(0)(0)
        Catch ex As Exception
            SelectorArray(0).byEventLog = False
        End Try
    End Sub
    Private Function Get_ppsRepo_Connection() As OdbcConnection
        Try
            ppsRepo_Connection.Open()
            ppsRepo_Cmd = ppsRepo_Connection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection for ppsRepo table" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return ppsRepo_Connection
    End Function
    Private Sub LoadWord(ByRef RptQuery As String)
        Dim SaveName As String = Path.GetTempPath + ds_ppsRepo.Tables(0).Rows(0)(30)
        Dim TempDSNFile As String = "TempDSN" + userstafky.ToString.Trim + "_" + Now.ToString
        Dim viewname As String
        TempDSNFile = TempDSNFile.Replace("/", "_")
        TempDSNFile = TempDSNFile.Replace(" ", "_")
        TempDSNFile = Path.GetTempPath + TempDSNFile.Replace(":", "_") + ".odc"
        viewname = "WordTempView_" + userstafky.ToString.Trim + "_" + Now.ToString
        viewname = viewname.Replace("/", "_")
        viewname = viewname.Replace(" ", "_")
        viewname = viewname.Replace(":", "_")

        Dim oFileStream As System.IO.FileStream
        oFileStream = New System.IO.FileStream(SaveName, System.IO.FileMode.Create)
        oFileStream.Write(ds_ppsRepo.Tables(0).Rows(0)(29), 0, ds_ppsRepo.Tables(0).Rows(0)(29).length - 1)
        oFileStream.Close()
        Dim wdApp As Object
        Dim rat As String

        Dim strContents As String
        Dim objReader As StreamReader
        Dim readit As Boolean = True
        Try

            objReader = New StreamReader("Q:\PPSDotNet\PPSDotNet.odc")
            strContents = objReader.ReadToEnd()
            objReader.Close()
        Catch Ex As Exception
            readit = False
        End Try

        Dim objWriter As StreamWriter
        If readit Then
            Try
                strContents = strContents.Replace("clients", "SQLData")
                strContents = strContents.Replace("PPSDotNet", odbcdatabase.Trim)
                strContents = strContents.Replace("User ID=sa;", "") ' "User ID=" + odbcusername.Trim + ";Password=" + loginpass.Trim)
                strContents = strContents.Replace("Data Source=CRAIG\PPServer", "Data Source=" + odbcservername.Trim)
                objWriter = New StreamWriter(TempDSNFile)
                objWriter.Write(strContents)
                objWriter.Close()
            Catch Ex As Exception
                readit = False
            End Try
        End If


        Try
            wdApp = CreateObject("Word.Application")
            With wdApp
                .Visible = True
                .WindowState = 1 'wdWindowStateMaximize
                StrToFile(Chr(13) + Chr(10), Path.GetTempPath + "EMPTY.ODC")
                .Documents.Open(Path.GetTempPath + ds_ppsRepo.Tables(0).Rows(0)(30))
                .ActiveWindow.View.ShowFieldCodes = 0
                '.ActiveDocument.MailMerge.OpenDataSource("", False, False, True, False, "", "", "", "", False, wdOpenFormatAuto, "Provider=SQLOLEDB.1;Persist Security Info=False;User ID=" + odbcusername.Trim + ";Initial Catalog=" + odbcdatabase.Trim + ";Data Source=" + odbcservername.Trim + ";Use Procedure for Prepare=1;Auto Translate=True;Packet Size=4096;Workstation ID=CRAIG;Use Encryption for Data=False;Tag with column collation w" _
                'If ds_ppsRepo.Tables(0).Rows(0)(1).trim.length > 255 Then

                rat = "CREATE VIEW " + viewname.Trim + " AS " + RptQuery 'ds_ppsRepo.Tables(0).Rows(0)(1).trim
                ppsRepo_Cmd.CommandText = rat
                Dim ViewCreated As Boolean = True
                Try
                    ppsRepo_Cmd.ExecuteNonQuery()
                Catch ex2 As Exception
                    'strtofile(.deferredupdates[z]+chr(13)+chr(10)+message()+chr(13)+chr(10),"inscmds",1)
                    ViewCreated = False
                End Try
                If ViewCreated Then
                    Dim strconn2 As String = "DSN=CRAIG_PPServer;SERVER=CRAIG\PPServer;DATABASE=PPSDotNet;UID=KPeters;PWD=willow"
                    .ActiveDocument.MailMerge.MainDocumentType = 3 'wdCatalog
                    Dim MergeQuery As String = "Select * from " + Chr(34) + viewname + Chr(34) + IIf(OrderViewByClause Is Nothing, "", " " + OrderViewByClause)
                    Try
                        .ActiveDocument.MailMerge.OpenDataSource(Path.GetTempPath + "EMPTY.ODC", , , , , , , , , , , strconn2, MergeQuery)
                    Catch ex3 As Exception
                        System.Threading.Thread.Sleep(1000)
                        .ActiveDocument.MailMerge.OpenDataSource(Path.GetTempPath + "EMPTY.ODC", , , , , , , , , , , strconn2, MergeQuery)
                    End Try
                End If
                'MsgBox("maximum query length for Word is 510 characters")
                'Else
                '    If ds_ppsRepo.Tables(0).Rows(0)(1).trim.length > 255 Then
                '        .ActiveDocument.MailMerge.OpenDataSource("", wdOpenFormatAuto, False, False, True, False, "", "", False, "", "", _
                '          "Driver={SQL Server};SERVER=" + odbcservername.Trim + ";DATABASE=" + odbcdatabase.Trim + ";UID=" + odbcusername.Trim + ";PWD=" + loginpass.Trim + ";", _
                '          RptQuery.Trim.Substring(0, 255), RptQuery.Trim.Substring(255))
                '        'ds_ppsRepo.Tables(0).Rows(0)(1).trim.substring(0, 255), ds_ppsRepo.Tables(0).Rows(0)(1).trim.substring(255))
                '    Else

                '        .ActiveDocument.MailMerge.OpenDataSource("", wdOpenFormatAuto, False, False, True, False, "", "", False, "", "", _
                '          "Driver={SQL Server};SERVER=" + odbcservername.Trim + ";DATABASE=" + odbcdatabase.Trim + ";UID=" + odbcusername.Trim + ";PWD=" + loginpass.Trim + ";", _
                '          RptQuery.Trim)
                '        'ds_ppsRepo.Tables(0).Rows(0)(1).trim)
                '    End If
                'End If

                With .ActiveDocument.MailMerge
                    .Destination = wdSendToNewDocument
                    .SuppressBlankLines = True
                    With .DataSource
                        .FirstRecord = wdDefaultFirstRecord
                        .LastRecord = wdDefaultLastRecord
                    End With
                    .Execute(False)
                End With
                Do While .Selection.Find.Execute("~NO LINE~")
                    .Selection.Delete()
                    .Selection.Delete(wdCharacter, 1)
                Loop
                If .ActiveWindow.View.SplitSpecial <> wdPaneNone Then
                    .ActiveWindow.Panes(2).Close()
                End If
                If .ActiveWindow.ActivePane.View.Type = wdNormalView Or .ActiveWindow.ActivePane.View.Type = wdOutlineView Then
                    .ActiveWindow.ActivePane.View.Type = wdPrintView
                End If
                .ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
                With .selection
                    .Find.Execute("~RPTNAME~", 0, 0, 0, 0, 0, 1, wdFindContinue, 0, RptName.Trim, wdReplaceAll)
                    .Find.Execute("~AGENCYNAME~", 0, 0, 0, 0, 0, 1, wdFindContinue, 0, AgencyName.Trim, wdReplaceAll)
                    .Find.Execute("~REFERTOOBJ~", 0, 0, 0, 0, 0, 1, wdFindContinue, 0, ReferToObj.Trim, wdReplaceAll)
                    .Find.Execute("~PDATE~", 0, 0, 0, 0, 0, 1, wdFindContinue, 0, GetMonthName(Now) + " " + DatePart(DateInterval.Day, Now).ToString.Trim + ", " + DatePart(DateInterval.Year, Now).ToString.Trim, wdReplaceAll)
                End With
                If .Selection.HeaderFooter.IsHeader = True Then
                    .ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageFooter
                Else
                    .ActiveWindow.ActivePane.View.SeekView = wdSeekCurrentPageHeader
                End If
                With .selection
                    .Find.Execute("~RPTNAME~", 0, 0, 0, 0, 0, 1, wdFindContinue, 0, RptName.Trim, wdReplaceAll)
                    .Find.Execute("~AGENCYNAME~", 0, 0, 0, 0, 0, 1, wdFindContinue, 0, AgencyName.Trim, wdReplaceAll)
                    .Find.Execute("~REFERTOOBJ~", 0, 0, 0, 0, 0, 1, wdFindContinue, 0, ReferToObj.Trim, wdReplaceAll)
                    .Find.Execute("~PDATE~", 0, 0, 0, 0, 0, 1, wdFindContinue, 0, GetMonthName(Now) + " " + DatePart(DateInterval.Day, Now).ToString.Trim + ", " + DatePart(DateInterval.Year, Now).ToString.Trim, wdReplaceAll)
                End With
                .ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
            End With

        Catch ex As Exception
            MsgBox("Error creating report: " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
        Finally
            Dim WordUpForm As New WordUp
            WordUpForm.ShowDialog()
            Try
                rat = "DROP VIEW " + viewname.Trim
                ppsRepo_Cmd.CommandText = rat
                Dim ViewDropped As Boolean = True
                Try
                    ppsRepo_Cmd.ExecuteNonQuery()
                Catch ex3 As Exception
                    'strtofile(.deferredupdates[z]+chr(13)+chr(10)+message()+chr(13)+chr(10),"inscmds",1)
                    ViewDropped = False
                End Try
                wdApp.application.exit()
            Catch ex2 As Exception
                'strtofile(.deferredupdates[z]+chr(13)+chr(10)+message()+chr(13)+chr(10),"inscmds",1)
                Dim wtfc As Boolean = False
            End Try

        End Try
        OrderViewByClause = ""
    End Sub
    Private Function BuildQuery(ByVal TheQuery As String, ByVal TheWhereClause As String, ByVal TheOrderByClause As String) As String
        Dim NewQuery As String
        Dim mule As Integer
        Dim mcensusdat As DateTime
        Dim mBeginDay As String
        Dim mBeginDate As DateTime
        NewQuery = TheQuery.Trim
        With oReportScreen
            '    If .CliBox.Visible Then
            '        If .CliBox.Items(.CliBox.SelectedIndex).tolower.indexof("one") >= 0 _
            '        Or .CliBox.Items(.CliBox.SelectedIndex).tolower.indexof("other") >= 0 Then
            '            'get clientkey from selcli
            '            For mule = 0 To allClient.GetUpperBound(0)
            '                If allClient(mule).clifull = .SelCli.Items(.SelCli.SelectedIndex) Then
            '                    If TheWhereClause Is Nothing Then
            '                        TheWhereClause = "Where " + DBF2Repo + ".client_key = '" + allClient(mule).clikey.ToString.Trim + "'"
            '                    Else
            '                        TheWhereClause = TheWhereClause + " AND " + DBF2Repo + ".client_key = '" + allClient(mule).clikey.ToString.Trim + "'"
            '                    End If
            '                    Exit For
            '                End If
            '            Next
            '        ElseIf .CliBox.Items(.CliBox.SelectedIndex).tolower.indexof("assessnent") >= 0 Then
            '            '
            '        ElseIf .CliBox.Items(.CliBox.SelectedIndex).tolower.indexof("all") >= 0 Then
            '            'do nothing
            '        Else
            '            For mule = 0 To allClient.GetUpperBound(0)
            '                If allClient(mule).clifull = .CliBox.Items(.CliBox.SelectedIndex) Then
            '                    If TheWhereClause Is Nothing Then
            '                        TheWhereClause = "Where " + DBF2Repo + ".client_key = '" + allClient(mule).clikey.ToString.Trim + "'"
            '                    Else
            '                        TheWhereClause = TheWhereClause + " AND " + DBF2Repo + ".client_key = '" + allClient(mule).clikey.ToString.Trim + "'"
            '                    End If
            '                    Exit For
            '                End If
            '            Next
            '        End If
            '    End If
            '    '
            '    If .StaffBox.Visible Then
            '        If .StaffBox.Items(.StaffBox.SelectedIndex).tolower.indexof("other") >= 0 Then
            '            'get staff_key from selstaff
            '            For mule = 0 To allStaff.GetUpperBound(0)
            '                If allStaff(mule).StaffName = .SelStaff.Items(.SelStaff.SelectedIndex) Then
            '                    If TheWhereClause Is Nothing Then
            '                        TheWhereClause = "Where staff.staff_key='" + allStaff(mule).StaffKey.ToString.Trim + "'"
            '                    Else
            '                        TheWhereClause = TheWhereClause + " AND staff.staff_key='" + allStaff(mule).StaffKey.ToString.Trim + "'"
            '                    End If
            '                    Exit For
            '                End If
            '            Next
            '        ElseIf .StaffBox.Items(.StaffBox.SelectedIndex).tolower.indexof("all") >= 0 Then
            '            'do nothing
            '        Else
            '            For mule = 0 To allStaff.GetUpperBound(0)
            '                If allStaff(mule).StaffName = .StaffBox.Items(.StaffBox.SelectedIndex) Then
            '                    If TheWhereClause Is Nothing Then
            '                        TheWhereClause = "Where staff.staff_key='" + allStaff(mule).StaffKey.ToString.Trim + "'"
            '                    Else
            '                        TheWhereClause = TheWhereClause + " AND staff.staff_key='" + allStaff(mule).StaffKey.ToString.Trim + "'"
            '                    End If
            '                    Exit For
            '                End If
            '            Next
            '        End If
            '    End If
            '    If .DomBox.Visible Then
            '        If .DomBox.Items(.DomBox.SelectedIndex).tolower.indexof("other") >= 0 Then
            '            If TheWhereClause Is Nothing Then
            '                TheWhereClause = "Where"
            '            End If
            '        End If

            '    End If
            If glCustomCalif And SelectorArray(0).SignDocument Then
                If .ReviewCombo.Visible And .ReviewCombo.SelectedIndex < 0 Then
                    .ReviewCombo.SelectedIndex = 0
                End If
                If .ReviewCombo.Visible And .ReviewCombo.SelectedIndex >= 0 Then
                    PrevReviewPrint = True
                    Archiverpt = False
                    ReDim Preserve SelectorArray(1) 'declare holdselectorarray[alen(.selectorarray,1)]
                    SelectorArray(1).byClient = SelectorArray(0).byClient
                    SelectorArray(1).byAI = SelectorArray(0).byAI
                    SelectorArray(1).byAssessments = SelectorArray(0).byAssessments
                    SelectorArray(1).byDate = SelectorArray(0).byDate
                    SelectorArray(1).byDateRange = SelectorArray(0).byDateRange
                    SelectorArray(1).DefaultDateRange = SelectorArray(0).DefaultDateRange
                    SelectorArray(1).DateRangeQty = SelectorArray(0).DateRangeQty
                    SelectorArray(1).byPlanFolder = SelectorArray(0).byPlanFolder
                    SelectorArray(1).byServObj = SelectorArray(0).byServObj
                    SelectorArray(1).byLocation = SelectorArray(0).byLocation
                    SelectorArray(1).byStaff = SelectorArray(0).byStaff
                    SelectorArray(1).byDayOfWeek = SelectorArray(0).byDayOfWeek
                    SelectorArray(1).BetweenStaysDte = SelectorArray(0).BetweenStaysDte
                    SelectorArray(1).byDomain = SelectorArray(0).byDomain
                    SelectorArray(1).byCategory = SelectorArray(0).byCategory
                    SelectorArray(1).byLibItems = SelectorArray(0).byLibItems
                    SelectorArray(1).byPrograms = SelectorArray(0).byPrograms
                    SelectorArray(1).FillDates = SelectorArray(0).FillDates
                    SelectorArray(1).byAudit = SelectorArray(0).byAudit
                    SelectorArray(1).SignDocument = SelectorArray(0).SignDocument
                    SelectorArray(1).byEventLog = SelectorArray(0).byEventLog
                    '
                    SelectorArray(0).byClient = False
                    SelectorArray(0).byAI = False
                    SelectorArray(0).byAssessments = False
                    SelectorArray(0).byDate = False
                    SelectorArray(0).byDateRange = False
                    SelectorArray(0).DefaultDateRange = ""
                    SelectorArray(0).DateRangeQty = 0
                    SelectorArray(0).byPlanFolder = False
                    SelectorArray(0).byServObj = False
                    SelectorArray(0).byLocation = False
                    SelectorArray(0).byStaff = False
                    SelectorArray(0).byDayOfWeek = False
                    SelectorArray(0).BetweenStaysDte = False
                    SelectorArray(0).byDomain = False
                    SelectorArray(0).byCategory = False
                    SelectorArray(0).byLibItems = False
                    SelectorArray(0).byPrograms = False
                    SelectorArray(0).FillDates = False
                    SelectorArray(0).byAudit = False
                    SelectorArray(0).SignDocument = False
                    SelectorArray(0).byEventLog = False
                ElseIf .ObjBox.Visible Then
                    PrevReviewPrint = False
                    Archiverpt = True
                    If .CliBox.Items(.CliBox.SelectedIndex).tolower = "all " Then
                        Archiverpt = False
                        DocuTitle = ""
                    ElseIf .ObjBox.Items(.ObjBox.SelectedIndex).tolower = "all objectives" Then
                        DocuTitle = "All Objectives "
                    ElseIf .ObjBox.Items(.ObjBox.SelectedIndex).tolower = "other objective" Or _
                    .ObjBox.Items(.ObjBox.SelectedIndex).tolower = "one objective" Then
                        DocuTitle = .SelObj.Items(.SelObj.SelectedIndex).replace(".", "").trim
                    ElseIf .ObjBox.Items(.ObjBox.SelectedIndex).tolower = "selected objectives" Then
                        DocuTitle = "Selected Objectives "
                    End If
                    If "" <> DocuTitle Then
                        If .DateFrom.Visible Then
                            DocuTitle = DocuTitle + " " + .DateFrom.Value.ToString.Replace("/", "-")
                            If .DateTo.Visible Then
                                DocuTitle = DocuTitle + " thru " + .DateTo.Value.ToString.Replace("/", "-")
                            End If
                        Else
                            DocuTitle = DocuTitle + " as of " + Now.ToString.Replace("/", "-")
                        End If
                    End If
                End If
            End If
            If Not DocuTitle Is Nothing Then
                DocuTitle = DocuTitle.Trim
            End If
            DidNother = False
            SaveQuery2Run = Query2Run
            '            If lower(.CliBox.list(.CliBox.listindex)) = "one" And "" = lower(.SelCli.list(.SelCli.listindex)) Then
            '                timedmessage("You must select a person to run this report.")
            '            Else
            '                RptName = .Rptname
            '                Public dodates, wp, san, nbf, nra
            '                dodates = False
            '                bailed = False
            '                wp = .ReportName.caption
            '                san = "P"
            'nbf={  /  /  }
            'nra={  /  /  }
            '* Check Query for existing Where clause.  Slice it out if it exists
            '                shownmsg = False
            '*.query2run = upper(.query2run)
            '                unionquerycount = 0
            'if " UNION ALL "$ upper(.query2run)  and   not  right(trim(lower(.proc2run)),5)="tsobj"  and   not  right(trim(lower(.proc2run)),6)="pn_due"
            '                    chop = upper(.Query2Run)
            '                    didemall = False
            '                    doinglast = False
            '                    Do While Not didemall
            '                        unionquerycount = unionquerycount + 1
            '    declare unionqueries[unionquerycount]
            '    declare whereclauses[unionquerycount]
            '                        lastunionall = at(" UNION ALL ", chop)
            '                        If doinglast Then
            '                            unionqueries([unionquerycount] = subs(.Query2Run, 1, Len(chop)))
            '                        Else
            '                            unionqueries([unionquerycount] = subs(.Query2Run, lastunionall + 11, Len(chop) - (lastunionall + 10)))
            '                        End If
            '                        chop = subs(chop, 1, lastunionall)
            '    if rat(" WHERE ",unionqueries[unionquerycount])>0
            '      lastwhere=rat(" WHERE ",unionqueries[unionquerycount])
            '      whereclauses[unionquerycount] = substr(unionqueries[unionquerycount], (lastwhere+1))
            '      unionqueries[unionquerycount] = substr(unionqueries[unionquerycount], 1, (lastwhere-1))
            '                        Else
            '                            whereclauses([unionquerycount] = "")
            '                        End If
            '    if  not  " UNION ALL "$ chop
            '                            If doinglast Then
            '                                didemall = True
            '                            Else
            '                                doinglast = True
            '                            End If
            '                        End If
            '                    Loop 'enddo()
            '                    wc = 3
            '                End If
            '                If rat(" WHERE ", upper(.Query2Run)) > 0 And rat(" WHERE ", upper(.Query2Run)) < Len(.Query2Run) And Not Right(Trim(lower(.Proc2Run)), 5) = "tsobj" And Not lower(.Proc2Run) = "medicaid" And Not lower(.Proc2Run) = "servprov" And Not lower(.Proc2Run) = "vendcert" Then
            '                    WhereClause = substr(.Query2Run, (rat(" WHERE ", upper(.Query2Run)) + 1), (Len(.Query2Run) - rat(" WHERE ", upper(.Query2Run))))
            '                    Query2Run = substr(.Query2Run, 1, rat(" WHERE ", upper(.Query2Run)))
            '                Else
            '                    WhereClause = ""
            '                    Query2Run = substr(.Query2Run, 1, Len(.Query2Run))
            '                End If
            '                crystalwhere = ""

            '* Report based on Clients
            ReferToOne = "One " + ReferToCli
            If ReferToOne = "One Person" Then '&& or  refertoone="Other Person"
                ReferToAll = "All People"
            Else
                ReferToAll = "All " + mkplural(ReferToCli)
            End If
            If SelectorArray(0).byClient Then
                Dim ClientClause As String
                If TheWhereClause = Nothing Then 'unionquerycount > 0 Then
                    '    ClientClause = " "
                    'ElseIf "" = WhereClause Then
                    ClientClause = " WHERE "
                Else
                    ClientClause = " AND "
                End If
                If .CliBox.Items(.CliBox.SelectedIndex).tolower = "assessment library" Then
                    DoAll = True
                    ClientClause = ""
                ElseIf .CliBox.Items(.CliBox.SelectedIndex).tolower = ReferToAll.ToLower Then
                    DoAll = True
                    If Not listoldcli Then 'unionquerycount > 0 And Not listoldcli Then
                        ClientClause = ClientClause + "clients.is_current=1 "
                        'For zuq = 1 To unionquerycount
                        'if ""=whereclauses[zuq]
                        '    whereclauses([zuq] = " WHERE clients.is_current=1 ")
                        'Else
                        '    whereclauses[zuq] = whereclauses[zuq] + " AND clients.is_current=1 "
                        'End If
                        'Next
                    ElseIf listoldcli Or Proc2Run.ToUpper.Trim.Substring(Proc2Run.Length - 7, 6) = "PN_DUE" Then
                        ClientClause = ""
                    Else
                        ClientClause = ClientClause + "clients.is_current=1"
                    End If
                Else
                    If Not (listoldcli Or Proc2Run.Length > 7 AndAlso Proc2Run.ToUpper.Trim.Substring(Proc2Run.Length - 7, 6) = "PN_DUE") Then
                        ClientClause = ClientClause + "clients.is_current=1 and "
                    End If
                    If DBF2Repo.ToUpper = "SESSIONS" _
                    Or (Proc2Run.ToUpper.Trim = "OBJMAIN" _
                    Or Proc2Run.ToLower.Trim = "objrptword" _
                    Or Proc2Run.ToUpper.Trim = "OBJLIST2") Then
                        ClientClause = ClientClause + "clients.client_key=" + ClientKey.ToString.Trim
                    Else
                        Dim ckPrefix As String
                        If "" <> DBF2Repo.Trim Then
                            ckPrefix = DBF2Repo.Trim + "."
                        ElseIf "AI_GIMN" = Proc2Run.ToUpper.Trim Then
                            ckPrefix = "clients."
                        ElseIf "IR_GIMN" = Proc2Run.ToUpper.Trim Then
                            ckPrefix = "clients."
                        ElseIf "EMPINJRPT" = Proc2Run.ToUpper.Trim Then
                            ckPrefix = "clients."
                        ElseIf "SEIZURE" = Proc2Run.ToUpper.Trim Then
                            ckPrefix = "clients."
                        ElseIf "" = DBF2Repo.Trim _
                        And TheQuery.LastIndexOf("clients") > TheQuery.LastIndexOf(" from ") Then
                            ckPrefix = "clients."
                        ElseIf Proc2Run.ToUpper.Trim = "CLIENT.DLW" _
                        Or Proc2Run.ToUpper.Trim = "CLIENT.DAT" Then
                            ckPrefix = "clients."
                        Else
                            ckPrefix = ""
                        End If
                        ClientClause = ClientClause + ckPrefix + "client_key=" + ClientKey.ToString.Trim
                    End If
                    'crystalwhere = "{clients.client_key} = " + LTrim(Str(.ClientKey))
                End If
                'If unionquerycount > 0 Then
                '    If "" <> Trim(clientclause) Then
                '        For zuq = 1 To unionquerycount
                '            ccl = clientclause
                '            if glcustom_calif  and  ( trim(.proc2run)='OBJMAIN'  or  trim(.proc2run)='objrptword'  or  trim(.proc2run)='OBJLIST2')  and  'BHVPLANS'$unionqueries[zuq]
                '                ccl = strtran(ClientClause, "OBJECTIV.client_key", "BHVPLANS.client_key")
                '            End If
                '            if ""=whereclauses[zuq]
                '                whereclauses([zuq] = " WHERE " + Trim(ccl))
                '                crystalwhere = Trim(ccl)
                '            Else
                '                whereclauses[zuq] = whereclauses[zuq] + " AND "+trim(ccl)
                '                crystalwhere = crystalwhere + " AND " + Trim(ccl)
                '            End If
                '        Next
                '    End If
                'Else
                TheWhereClause = TheWhereClause + ClientClause
                'End If
            End If

            If SelectorArray(0).byAI Then
                Dim aiWhereClause As String
                If TheWhereClause Is Nothing Then
                    aiWhereClause = " WHERE "
                Else
                    aiWhereClause = " AND "
                End If
                Dim aiLocClause As String = ""
                Dim aiNatClause As String = ""
                Dim aiPlaceClause As String = ""
                Dim aiAggClause As String = ""
                Dim aiITClause As String = ""
                Dim aiSevClause As String = ""
                Dim ClauseUsed As Boolean = False
                If .Check1.Checked Then ' > 0 Then
                    aiLocClause = " AI.LOCATION = " + "'" + .LuCombo.Items(.LuCombo.SelectedIndex).trim + "'"
                    ClauseUsed = True
                End If
                If .Check2.Checked Then ' > 0 Then
                    aiNatClause = " AI.NATURE = " + "'" + .NatCombo.Items(.NatCombo.SelectedIndex).trim + "'"
                    ClauseUsed = True
                End If
                If .Check3.Checked Then ' > 0 Then
                    aiPlaceClause = " AI.PLACE = " + "'" + .PlCombo.Items(.PlCombo.SelectedIndex).trim + "'"
                    ClauseUsed = True
                End If
                If .Check4.Checked Then ' > 0 Then
                    aiAggClause = IIf("" = AllAgg(.AggCombo.SelectedIndex).AggressorFirst, "", " AI.AGGFIRST = " + "'" + AllAgg(.AggCombo.SelectedIndex).AggressorFirst.Trim + "'") + IIf("" = AllAgg(.AggCombo.SelectedIndex).AggressorLast, "", " AI.AGGLAST = " + "'" + AllAgg(.AggCombo.SelectedIndex).AggressorLast.Trim + "'")
                    ClauseUsed = True
                End If
                If .Check5.Checked Then '> 0 Then
                    aiITClause = " AI_INJUR.INJURYTYPE = " + "'" + .ITCombo.Items(.ITCombo.SelectedIndex).trim + "'"
                    ClauseUsed = True
                End If
                If .Check6.Checked Then ' > 0 Then
                    aiSevClause = " AI_INJUR.SEVERITY = " + "'" + .SevCombo.Items(.SevCombo.SelectedIndex).Trim + "'"
                    ClauseUsed = True
                End If
                If Not ClauseUsed Then
                    aiWhereClause = ""
                Else
                    aiWhereClause = aiWhereClause + IIf("" = aiLocClause, "", aiLocClause + " AND ") + IIf("" = aiNatClause, "", aiNatClause + " AND ") + IIf("" = aiPlaceClause, "", aiPlaceClause + " AND ") + IIf("" = aiAggClause, "", aiAggClause + " AND ") + IIf("" = aiITClause, "", aiITClause + " AND ") + IIf("" = aiSevClause, "", aiSevClause + " AND ")
                End If
                '* remove last AND from aiWhereclause
                aiWhereClause = aiWhereClause.Substring(0, aiWhereClause.LastIndexOf(" AND") + 1) 'stuff(aiWhereClause, rat(" AND ", aiWhereClause), Len(" AND "), "")
                TheWhereClause = TheWhereClause + aiWhereClause
            End If


            If SelectorArray(0).byEventLog Then
                Dim evWhereClause As String
                If TheWhereClause Is Nothing Then
                    evWhereClause = " WHERE "
                Else
                    evWhereClause = " AND "
                End If
                Dim evLocClause As String = ""
                Dim evNatClause As String = ""
                Dim evPlaceClause As String = ""
                Dim evAggClause As String = ""
                Dim evITClause As String = ""
                Dim evSevClause As String = ""
                Dim ClauseUsed As Boolean = False

                If .Check1.Checked Then ' > 0 Then
                    evLocClause = " EVENTLOG.AUTH_KEY = " + AuthoRay(Math.Max(0, .LuCombo.SelectedIndex)).StaffKey.ToString.Trim 'ltrim(str(authoray[max(1,.LUCombo.ListIndex),2]))
                    ClauseUsed = True
                End If
                If .Check2.Checked Then ' > 0 Then
                    evNatClause = " EVENTLOG.CATEGORY = " + "'" + .NatCombo.Items(.NatCombo.SelectedIndex).trim + "'"
                    ClauseUsed = True
                End If
                If .Check3.Checked Then ' > 0 Then
                    evPlaceClause = " EVENTLOG.DISCIPLINE = " + "'" + .PlCombo.Items(.PlCombo.SelectedIndex).trim + "'"
                    ClauseUsed = True
                End If
                If Not ClauseUsed Then
                    evWhereClause = ""
                Else
                    evWhereClause = evWhereClause + IIf("" = evLocClause, "", evLocClause + " AND ") + IIf("" = evNatClause, "", evNatClause + " AND ") + IIf("" = evPlaceClause, "", evPlaceClause + " AND ") + IIf("" = evAggClause, "", evAggClause + " AND ") + IIf("" = evITClause, "", evITClause + " AND ") + IIf("" = evSevClause, "", evSevClause + " AND ")
                End If
                '* remove last AND from evWhereclause
                evWhereClause = evWhereClause.Substring(0, evWhereClause.LastIndexOf(" AND ") + 1)
                TheWhereClause = TheWhereClause + evWhereClause
            End If

            If SelectorArray(0).byAssessments Then
                Dim asmClause As String
                ReferToOne = "One " + ReferToCli
                ReferToOther = "Other " + ReferToCli
                If ReferToOne = "One Person" Or ReferToOther = "Other Person" Then
                    ReferToAll = "All People"
                Else
                    ReferToAll = "All " + mkplural(ReferToCli)
                End If
                If "" = WhereClause Then
                    asmClause = " WHERE "
                Else
                    asmClause = " AND "
                End If
                If .ObjBox.Items(.ObjBox.SelectedIndex) = "One Assessment" Then
                    asmClause = asmClause + "ASSESSMENTS.ASSESSMENT_KEY=" + allAssess(Math.Max(.SelObj.SelectedIndex, 0)).AssessKey.ToString.Trim
                Else
                    asmClause = ""
                End If
                TheWhereClause = TheWhereClause + asmClause
            End If

            '* Report for Single Date
            If SelectorArray(0).byDate And Not SelectorArray(0).BetweenStaysDte Then
                Dim SelectClause, FromClause As String
                If "" = WhereClause Then
                    WhereClause = " WHERE "
                Else
                    WhereClause = WhereClause + " AND "
                End If
                If SelectorArray(0).byDayOfWeek Then
                    SelectClause = TheQuery.Substring(0, TheQuery.IndexOf(" FROM "))
                    FromClause = TheQuery.Substring(TheQuery.IndexOf(" FROM " + 1), TheQuery.Length - TheQuery.IndexOf(" FROM "))
                    SelectClause = SelectClause + ", " + DBF2Repo.Trim + ".R" + WeekdayName(DatePart(DateInterval.Weekday, .DateFrom.Value)).ToUpper + " "

                    TheQuery = SelectClause + FromClause
                    TheWhereClause = TheWhereClause + Trim(DBF2Repo) + "." + WeekdayName(DatePart(DateInterval.Weekday, .DateFrom.Value)).ToUpper + "=1"
                Else
                    TheWhereClause = TheWhereClause + Trim(DBF2Repo) + "." + NameOfDateField.Trim + " = " + "'" + .DateFrom.Value + "'"
                    mcensusdat = .DateFrom.Value
                End If
            End If

            '* Report for Date Range
            If SelectorArray(0).byDateRange Then
                Dim nbf, nra As DateTime
                Dim DateClause As String
                nbf = .DateFrom.Value
                nra = .DateTo.Value
                If "" = NameOfDateField.Trim Then
                Else
                    'If unionquerycount > 0 Then
                    '    dateclause = " "
                    'ElseIf "" = WhereClause Then
                    If TheWhereClause Is Nothing Then
                        DateClause = " WHERE "
                    Else
                        DateClause = " AND "
                    End If
                    If #1/1/1900# = .DateFrom.Value And #1/1/1900# = .DateTo.Value Then
                        DateClause = ""
                    ElseIf #1/1/1900# = .DateFrom.Value And Not #1/1/1900# = .DateTo.Value Then
                        DateClause = DateClause + DBF2Repo.Trim + IIf("" = DBF2Repo.Trim, "", ".") + NameOfDateField.Trim + " < " + "'" + .DateTo.Value.ToString.Trim + "'"
                    ElseIf #1/1/1900# = .DateTo.Value And Not #1/1/1900# = .DateFrom.Value Then
                        DateClause = DateClause + DBF2Repo.Trim + IIf("" = DBF2Repo.Trim, "", ".") + NameOfDateField.Trim + " > " + "'" + .DateFrom.Value.ToString.Trim + "'"
                    Else
                        DateClause = DateClause + DBF2Repo.Trim + IIf("" = DBF2Repo.Trim, "", ".") + NameOfDateField.Trim + " BETWEEN " + "'" + .DateFrom.Value.ToString.Trim + "'" + " AND " + "'" + DateAdd(DateInterval.Day, 1, .DateTo.Value).ToString.Trim + "'"
                    End If
                    'If unionquerycount > 0 Then
                    '    If "" <> Trim(DateClause) Then
                    '        For zuq = 1 To unionquerycount
                    '            ccl = DateClause
                    '            if glcustom_calif  and  ( trim(.proc2run)='OBJMAIN'  or  trim(.proc2run)='objrptword'  or  trim(.proc2run)='OBJLIST2')  and  'BHVPLANS'$unionqueries[zuq]
                    '                ccl = strtran(ccl, "OBJECTIV.TARGET", "BTARGETS.DATETIME")
                    '            End If
                    '            if ""=whereclauses[zuq]
                    '                whereclauses([zuq] = " WHERE " + Trim(ccl))
                    '                crystalwhere = Trim(ccl)
                    '            Else
                    '                whereclauses[zuq] = whereclauses[zuq] + " AND "+trim(ccl)
                    '                crystalwhere = crystalwhere + " AND " + Trim(ccl)
                    '            End If
                    '        Next
                    '    End If
                    'Else
                    If Proc2Run.ToUpper.Trim = "MEDICAID" Or Proc2Run.ToUpper.Trim = "SERVPROV" Or Proc2Run.ToUpper.Trim = "VENDCERT" Then
                        TheQuery = TheQuery.Replace(">='01/01/1900'", ">='" + nbf.ToString.Trim + "'")
                        TheQuery = TheQuery.Replace("<=getdate()", "<='" + nra.ToString.Trim + "'")
                    Else
                        TheWhereClause = TheWhereClause + DateClause
                    End If
                    'End If
                End If
            End If

            '* selectorarray[6 & 7] are modifier values for selectorarray[5]

            If SelectorArray(0).byPlanFolder Then
            End If


            If SelectorArray(0).byServObj Then
                Dim ObjClause As String
                'If unionquerycount > 0 Then
                '    objclause = " "
                'ElseIf "" = WhereClause Then
                If TheWhereClause Is Nothing Then
                    ObjClause = " WHERE "
                Else
                    ObjClause = " AND "
                End If
                If .ObjBox.Items(.ObjBox.SelectedIndex).tolower = "all objectives" Then
                    ObjClause = ""
                ElseIf .ObjBox.Items(.ObjBox.SelectedIndex).tolower = "all notes" Then
                    ObjClause = ""
                ElseIf .ObjBox.Items(.ObjBox.SelectedIndex).tolower = "selected objectives" Then
                    If SelectedObjCount <= 0 Then
                        ObjClause = ""
                    Else
                        ObjClause = ObjClause + " ("
                    End If
                    'declare multilist[max(1,unionquerycount)]
                    'multilist = ""
                    Dim zz As Integer
                    Dim ccl As String
                    For zz = 0 To SelectedObjArray.GetUpperBound(0) '.Selected_obj_count
                        ccl = SelectedObjArray(zz).Table.Trim + "." + SelectedObjArray(zz).KeyName.Trim + " = " + SelectedObjArray(zz).Key.ToString.Trim
                        'If unionquerycount > 0 Then
                        '    For zuq = 1 To unionquerycount
                        '        if rat(.Selected_obj_Array[zz,3],unionqueries[zuq])> rat(" FROM ",unionqueries[zuq])
                        '            if ""=multilist[zuq]
                        '                multilist([zuq] = Trim(ccl))
                        '            Else
                        '                multilist[zuq] = multilist[zuq] + " OR "+ trim(ccl)
                        '            End If
                        '        End If
                        '    Next
                        'Else
                        ObjClause = ObjClause + ccl
                        If zz < SelectedObjArray.GetUpperBound(0) Then '.Selected_obj_count Then
                            ObjClause = ObjClause + " or "
                        End If
                        'End If
                    Next
                    'For zuq = 1 To unionquerycount
                    '    if ""<>multilist[zuq]
                    '        if ""=whereclauses[zuq]
                    '            whereclauses[zuq] = " WHERE "+ multilist[zuq]
                    '        Else
                    '            whereclauses[zuq] = whereclauses[zuq] + " AND ( "+ multilist[zuq]+" )"
                    '        End If
                    '        crystalwhere = whereclauses[zuq]
                    '    End If
                    'Next
                    If SelectedObjCount > 0 Then
                        ObjClause = ObjClause + ")"
                    End If
                ElseIf RptName.ToUpper.Trim = "SERVICE NOTES SUMMARY" Then
                    ObjClause = ObjClause + "rtrim(" + DBF2Repo.Trim + ".objno) + ':'+rtrim(" + DBF2Repo.Trim + ".title) = '" + AllServices(.SelObj.SelectedIndex) + "'"
                ElseIf DBF2Repo.ToUpper.Trim = "SERVOBJ" Then
                    ObjClause = ObjClause + DBF2Repo.Trim + "." + "objno = '" + AllObj(.SelObj.SelectedIndex).ObjNo.Trim + "' AND " + DBF2Repo.Trim + "." + "title = '" + AllObj(.SelObj.SelectedIndex).Title.Trim + "'"
                ElseIf AllObj(.SelObj.SelectedIndex).Title = "<no objectives found>" Then
                    ObjClause = ObjClause + "2=3"
                Else
                    ObjClause = ObjClause + AllObj(.SelObj.SelectedIndex).Table.Trim + "." + AllObj(.SelObj.SelectedIndex).KeyName.Trim + " = " + AllObj(.SelObj.SelectedIndex).Key.ToString.Trim
                    'For zuq = 1 To unionquerycount
                    '    if rat(.allobj[.selobj.listindex,5] ,unionqueries[zuq])> rat(" FROM ",unionqueries[zuq])
                    '        if ""=whereclauses[zuq]
                    '            whereclauses([zuq] = " WHERE " + ObjClause)
                    '        Else
                    '            whereclauses[zuq] = whereclauses[zuq] + " AND "+objclause
                    '        End If
                    '        crystalwhere = whereclauses[zuq]
                    '    Else
                    '        if ""=whereclauses[zuq]
                    '            whereclauses([zuq] = " WHERE 1=2")
                    '        Else
                    '            whereclauses[zuq] = whereclauses[zuq] + " AND 1=2"
                    '        End If
                    '    End If
                    'Next
                End If
                If RptName.ToLower.Trim = "progress notes" Or RptName.ToLower.Trim = "progress notes (" Then
                    If Not .Check7.Checked Then
                        If "" = ObjClause And "" = TheWhereClause Then
                            ObjClause = " WHERE "
                        Else
                            ObjClause = ObjClause + " AND "
                        End If
                        ObjClause = ObjClause + "prognote.printed = 0"
                    End If
                End If
                'If unionquerycount > 0 Then
                'Else
                TheWhereClause = TheWhereClause + ObjClause
                'End If
            End If

            If SelectorArray(0).byLocation Then
                Dim LocClause As String
                If TheWhereClause Is Nothing Then
                    LocClause = " WHERE "
                Else
                    LocClause = " AND "
                End If
                If .LoCombo.Items(.LoCombo.SelectedIndex) = "All Locations" Then
                    LocClause = ""
                Else
                    LocClause = LocClause + DBF2Repo.Trim + ".LOCATION = " + "'" + .LoCombo.Items(.LoCombo.SelectedIndex) + "'"
                End If
                TheWhereClause = TheWhereClause + LocClause
            End If

            If SelectorArray(0).byStaff Then
                Dim StaffClause As String
                If TheWhereClause Is Nothing Then
                    StaffClause = " WHERE "
                Else
                    StaffClause = " AND "
                End If
                If .StaffBox.Items(.StaffBox.SelectedIndex) = "All Staff" Then
                    DoAll = True
                    StaffClause = ""
                Else
                    If .StaffBox.Items(.StaffBox.SelectedIndex) = "Other Staff" Then
                        StaffClause = StaffClause + "STAFF.STAFF_KEY=" + allStaff(.SelStaff.SelectedIndex).StaffKey.ToString.Trim
                    Else
                        StaffClause = StaffClause + "STAFF.STAFF_KEY=" + StaffKey.ToString.Trim
                    End If
                End If
                TheWhereClause = TheWhereClause + StaffClause
            End If

            If SelectorArray(0).byDayOfWeek Then
                mBeginDay = WeekdayName(DatePart(DateInterval.Weekday, .DateFrom.Value))
                mBeginDate = .DateFrom.Value
            End If

            '* Census report where items are selected based on report date being between STAYS.ARRIVED and STAYS.LEFT
            If SelectorArray(0).BetweenStaysDte Then
                Dim BetweenClause As String
                If TheWhereClause Is Nothing Then
                    BetweenClause = " WHERE "
                Else
                    BetweenClause = " AND "
                End If
                mcensusdat = .DateFrom.Value
                BetweenClause = BetweenClause + "('" + .DateFrom.Value.ToString.Trim + "' between stays.arrived and (stays.leftdate-1))"
                BetweenClause = BetweenClause + " or ('" + .DateFrom.Value.ToString.Trim + "' > stays.arrived and stays.leftdate = '1/1/1900')"
                TheWhereClause = TheWhereClause + BetweenClause
            End If

            If SelectorArray(0).byDomain Then
                Dim ProgClause As String
                If TheWhereClause Is Nothing Then
                    ProgClause = " WHERE "
                Else
                    ProgClause = " AND "
                End If
                If ProgKey > 0 Then
                    ProgClause = ProgClause + "PROGLIB.PROGRAM_KEY=" + ProgKey.ToString.Trim
                Else
                    If "" <> DomainName.Trim Then
                        ProgClause = ProgClause + "PROGLIB.DOMAINN='" + DomainName.Trim + "' "
                        If "" <> KeyWord.Trim Then
                            ProgClause = ProgClause + "AND PROGLIB.KEYWORDS LIKE '%" + KeyWord.Trim + "%' "
                        End If
                    Else
                        If "" <> KeyWord.Trim Then
                            ProgClause = ProgClause + "PROGLIB.KEYWORDS LIKE '%" + KeyWord.Trim + "%' "
                        Else
                            ProgClause = ""
                        End If
                    End If
                End If
                TheWhereClause = TheWhereClause + ProgClause
            End If

            If SelectorArray(0).byCategory Then
            End If

            If SelectorArray(0).byLibItems Then
                Dim TblClause As String
                If "" = WhereClause Then
                    TblClause = " WHERE "
                Else
                    TblClause = " AND "
                End If
                If .KeyBox.Items(.KeyBox.SelectedIndex).trim = "All Tables" Then
                    TblClause = ""
                Else
                    TblClause = TblClause + "INFORMATION_SCHEMA.COLUMNS.TABLE_NAME = '" + .ProgBox.Items(.ProgBox.SelectedIndex).trim + "'"
                End If
                TheWhereClause = TheWhereClause + TblClause
            End If

            If SelectorArray(0).byPrograms Then
                '* see .selectorarray[14]
            End If

            If SelectorArray(0).FillDates Then
                DoDates = .Check7.Checked
                san = IIf(.Check8.Checked, "P", "S")
            End If

            If SelectorArray(0).byAudit Then
                Dim ClauseUsed As Boolean = False
                Dim audWhereClause, audLocClause, audNatClause, audPlaceClause As String
                If "" = WhereClause Then
                    audWhereClause = " WHERE "
                Else
                    audWhereClause = " AND "
                End If
                audLocClause = ""
                audNatClause = ""
                audPlaceClause = ""
                If .Check1.Checked Then ' > 0 Then
                    audLocClause = " Audit.LoginName = " + "'" + .LuCombo.Items(.LuCombo.SelectedIndex).trim + "'"
                    ClauseUsed = True
                End If
                If .Check2.Checked Then ' > 0 Then
                    audNatClause = " Audit.TextData LIKE " + "'%" + .NatCombo.Items(.NatCombo.SelectedIndex).trim + "%'"
                    ClauseUsed = True
                End If
                If .Check3.Checked Then ' > 0 Then
                    audPlaceClause = " Audit.TextData LIKE " + "'%" + .PlCombo.Items(.PlCombo.SelectedIndex).trim + "%'"
                    ClauseUsed = True
                End If
                If Not ClauseUsed Then
                    audWhereClause = ""
                Else
                    audWhereClause = audWhereClause + IIf("" = audLocClause, "", audLocClause + " AND ") + IIf("" = audNatClause, "", audNatClause + " AND ") + IIf("" = audPlaceClause, "", audPlaceClause + " AND ")
                End If
                '* remove last AND from audWhereclause
                audWhereClause = audWhereClause.Substring(0, audWhereClause.LastIndexOf(" AND ")) ', audWhereclause), Len(" AND "), "")
                TheWhereClause = TheWhereClause + audWhereClause
            End If

            If SelectorArray(0).SignDocument Then
            End If

            If "" <> .addCondition.Text.Trim Then
                'If unionquerycount = 0 Then
                If TheWhereClause Is Nothing Then
                    TheWhereClause = " WHERE " + .addCondition.Text.Trim
                    'crystalwhere = Trim(.addCondition.value)
                Else
                    'progclause = " AND "
                    TheWhereClause = TheWhereClause + " AND " + .addCondition.Text.Trim
                    'crystalwhere = crystalwhere + " AND " + Trim(.addCondition.value)
                End If
                'Else
                '    For zuq = 1 To unionquerycount
                '        if ""=whereclauses[zuq]
                '            whereclauses([zuq] = " WHERE " + Trim(.addCondition.value))
                '            crystalwhere = Trim(.addCondition.value)
                '        Else
                '            progclause = " AND "
                '            whereclauses[zuq] = whereclauses[zuq] + " AND "+trim(.AddCondition.value)
                '            crystalwhere = crystalwhere + " AND " + Trim(.addCondition.value)
                '        End If
                '    Next
                'End If
            End If


            '*whereclause = "mcensudat BETWEEN STAYS.ARRIVED AND STAYS.LFT.........."
            '*!*  if " WHERE "$.query2run
            '*!*    .query2run=stuff(.query2run,rat(" WHERE ",.query2run)+7, whereclause+" and ",0)
            '*!*  else
            '*!*    .QUERY2RUN = .QUERY2RUN + " WHERE "+WHERECLAUSE
            '*!*  endif

            '*query2run=strtran(query2run,"mcensusdat","CAST('"+dtoc(mcensusdat)+"' as datetime)")

            'If unionquerycount = 0 Then

            If TheQuery.ToUpper.IndexOf("WHERE 0=0") >= 0 Then
                If Not TheWhereClause = "" Then
                    NewQuery = TheQuery.ToUpper.Replace("WHERE 0=0", TheWhereClause)
                Else
                    NewQuery = TheQuery.ToUpper
                End If
            Else
                NewQuery = TheQuery + " " + TheWhereClause.Trim
            End If
            If NewQuery.ToUpper.IndexOf("ORDER BY 'PPSORDERBY'") >= 0 Then
                NewQuery = NewQuery.ToUpper.Replace("ORDER BY 'PPSORDERBY'", TheOrderByClause.Trim)
            ElseIf NewQuery.IndexOf("UNION ALL") > 0 Then
                OrderViewByClause = TheOrderByClause
            Else
                NewQuery = NewQuery + " " + TheOrderByClause
            End If

            If Not userallrig Then
                Dim GrantsClause As String
                If NewQuery.ToUpper.IndexOf("CLIENTS ") > 0 Then
                    GrantsClause = "CLIENTS JOIN GRANTS ON CLIENTS.CLIENT_KEY = GRANTS.CLIENT_KEY AND GRANTS.STAFF_KEY = " + StaffKey.ToString.Trim + " "
                    NewQuery = NewQuery.ToUpper.Replace("CLIENTS ", GrantsClause)
                Else
                    If NewQuery.ToUpper.IndexOf("CLIENTS, ") > 0 Then
                        GrantsClause = "CLIENTS JOIN GRANTS ON CLIENTS.CLIENT_KEY = GRANTS.CLIENT_KEY AND GRANTS.STAFF_KEY = " + StaffKey.ToString.Trim + ","
                        NewQuery = NewQuery.ToUpper.Replace("CLIENTS,", GrantsClause)
                    End If
                End If
            End If
            'Else
            '    Query2Run = ""
            '    For zuq = 1 To unionquerycount
            '        If Not userallrig Then
            '            if at("CLIENTS ",upper(unionqueries[zuq])) > 0
            '                grantsclause = "CLIENTS JOIN GRANTS ON CLIENTS.CLIENT_KEY = GRANTS.CLIENT_KEY AND GRANTS.STAFF_KEY = " + LTrim(Str(.StaffKey)) + " "
            '                unionqueries[zuq] = stuff(unionqueries[zuq], at("CLIENTS ",upper(unionqueries[zuq])),7,grantsclause)
            '            Else
            '                if at("CLIENTS, ",upper(unionqueries[zuq])) > 0
            '                    grantsclause = "CLIENTS JOIN GRANTS ON CLIENTS.CLIENT_KEY = GRANTS.CLIENT_KEY AND GRANTS.STAFF_KEY = " + LTrim(Str(.StaffKey)) + ","
            '                    unionqueries[zuq] = stuff(unionqueries[zuq], at("CLIENTS,",upper(unionqueries[zuq])),7,grantsclause)
            '                End If
            '            End If
            '        End If
            '        query2run = query2run + unionqueries[zuq]+ " "+whereclauses[zuq] +iif(zuq=unionquerycount,""," UNION ALL ") && + " " + .orderedby  was upper(.orderedby)
            '    Next
            'End If

        End With
        '
        Return NewQuery
    End Function
    Private Sub PerformLogicBindings()
        With oReportScreen
            AddHandler .btnOK.Click, AddressOf ActionOn_Ok_Click
            AddHandler .btnCancel.Click, AddressOf ActionOn_Cancel_Click
            AddHandler .DomBox.SelectedIndexChanged, AddressOf ActionOn_DomBox_SelectedIndexChanged
            AddHandler .StaffBox.SelectedIndexChanged, AddressOf ActionOn_StaffBox_SelectedIndexChanged
            AddHandler .CliBox.SelectedIndexChanged, AddressOf ActionOn_CliBox_SelectedIndexChanged
            AddHandler .SelStaff.SelectedIndexChanged, AddressOf ActionOn_SelStaff_SelectedIndexChanged
            AddHandler .SelCli.SelectedIndexChanged, AddressOf ActionOn_SelCli_SelectedIndexChanged
            AddHandler .ObjBox.SelectedIndexChanged, AddressOf ActionOn_ObjBox_SelectedIndexChanged
            AddHandler .KeyBox.SelectedIndexChanged, AddressOf ActionOn_KeyBox_SelectedIndexChanged
            AddHandler .PlanBox.SelectedIndexChanged, AddressOf ActionOn_PlanBox_SelectedIndexChanged
            AddHandler .PlanCombo.SelectedIndexChanged, AddressOf ActionOn_PlanCombo_SelectedIndexChanged
            AddHandler .ProgBox.SelectedIndexChanged, AddressOf ActionOn_ProgBox_SelectedIndexChanged
            AddHandler .RevisionCombo.SelectedIndexChanged, AddressOf ActionOn_RevisionCombo_SelectedIndexChanged
            AddHandler .SelPlan.SelectedIndexChanged, AddressOf ActionOn_SelPlan_SelectedIndexChanged
            AddHandler .KeyText.LostFocus, AddressOf ActionOn_KeyText_LostFocus
            AddHandler .SelProg.SelectedIndexChanged, AddressOf ActionOn_SelProg_SelectedIndexChanged
            AddHandler .Unselected_Obj.DoubleClick, AddressOf ActionOn_Unselected_Obj_DoubleClick
            AddHandler .Selected_Obj.DoubleClick, AddressOf ActionOn_Selected_Obj_DoubleClick
            AddHandler .Select_This_Obj.Click, AddressOf ActionOn_Select_This_Obj_Click
            AddHandler .Unselect_This_Obj.Click, AddressOf ActionOn_Unselect_This_Obj_Click
            AddHandler .LuCombo.SelectedIndexChanged, AddressOf ActionOn_LuCombo_SelectedIndexChanged
            AddHandler .NatCombo.SelectedIndexChanged, AddressOf ActionOn_NatCombo_SelectedIndexChanged
            AddHandler .PlanCombo.SelectedIndexChanged, AddressOf ActionOn_PlCombo_SelectedIndexChanged
            AddHandler .AggCombo.SelectedIndexChanged, AddressOf ActionOn_AggCombo_SelectedIndexChanged
            AddHandler .ITCombo.SelectedIndexChanged, AddressOf ActionOn_ITCombo_SelectedIndexChanged
            AddHandler .SevCombo.SelectedIndexChanged, AddressOf ActionOn_SevCombo_SelectedIndexChanged

        End With 'oReportScreen
    End Sub
    Friend Sub ActionOn_Ok_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)
        Dim RptQuery As String
        RptQuery = BuildQuery(Query2Run, WhereClause, OrderedBy)
        If RepoType = "WordSQL" Then
            LoadWord(RptQuery)
        ElseIf RptName.Trim = "Data Collection Form" Then
        ElseIf RptName.Trim = "Learning Sessions Summary" Then
        ElseIf RptName.Trim = "NC(Page4)" Then
        ElseIf RptName.Trim = "Progress(Notes)" Then
        ElseIf RptName.Trim = "Program(Listing)" Then
        ElseIf RptName.Trim = "Billing(Summary)" Then
        ElseIf RptName.Trim = "Progress Factor Report" Then
            'ElseIf RptName.Trim = "Objectives by Responsible Person" Then
            '    LoadWord(RptQuery)
        ElseIf RptName.Trim = "Terminated Objectives History" Then
            'ElseIf RptName.Trim = "Birthdays" Then
            '    LoadWord(RptQuery)
        ElseIf RptName.Trim = "Contact(Labels)" Then
            'ElseIf RptName.Trim = "Contact Report" Then
            '    LoadWord(RptQuery)
        ElseIf RptName.Trim = "Services and Assignments" Then
        ElseIf RptName.Trim = "Daily Location Schedule" Then
            'ElseIf RptName.Trim = "Current Medications" Then
            '    LoadWord(RptQuery)
            'ElseIf RptName.Trim = "Current Staff" Then
            '    LoadWord(RptQuery)
            'ElseIf RptName.Trim = "Employment Anniversaries" Then
            '    LoadWord(RptQuery)
        ElseIf RptName.Trim = "Key(Information)" Then
        ElseIf RptName.Trim = "Mailing(Labels)" Then
        ElseIf RptName.Trim = "People(Served)" Then
        ElseIf RptName.Trim = "Provider(Labels)" Then
        ElseIf RptName.Trim = "Staff(Labels)" Then
        ElseIf RptName.Trim = "Years of Staff Service" Then
            'ElseIf RptName.Trim = "Annual Review Schedule" Then
            '    LoadWord(RptQuery)
        ElseIf RptName.Trim = "Assessment(Changes)" Then
            Assessment_Changes(RptQuery)
        ElseIf RptName.Trim = "Print Progress Graphs" Then
        ElseIf RptName.Trim = "Total Task Graph" Then
        ElseIf RptName.Trim = "Data Collection With Dates I" Then
            DataSked(RptQuery)
        ElseIf RptName.Trim = "Data Collection With Dates" Then
            ttStyle(RptQuery)
        ElseIf RptName.Trim = "Learning Sessions Detail Report" Then
        ElseIf RptName.Trim = "Assessments" Then
            PrintAssess(RptQuery)
        ElseIf RptName.Trim = "Behavior Support Plan (Word)" Then
        ElseIf RptName.Trim = "Behavior Support Plan (WP)" Then
        ElseIf RptName.Trim = "NC(Page1)" Then
        ElseIf RptName.Trim = "NC(Page2)" Then
        ElseIf RptName.Trim = "NC(Page3)" Then
            'ElseIf RptName.Trim = "Accidents and Incidents" Then
            '    LoadWord(RptQuery)
        ElseIf RptName.Trim = "Event Log" Then
        ElseIf RptName.Trim = "Notes Ready For Printing" Then
        ElseIf RptName.Trim = "Progress Notes Summary" Then
        ElseIf RptName.Trim = "Training Objective Listing" Then
            ObjList2(RptQuery)
        ElseIf RptName.Trim = "Individualized Support Plan (Word)" Then
        ElseIf RptName.Trim = "Data(Dictionary)" Then
        ElseIf RptName.Trim = "Individualized Support Plan (WP)" Then
        ElseIf RptName.Trim = "ISP(Assignments)" Then
        ElseIf RptName.Trim = "Billing(Detail)" Then
        ElseIf RptName.Trim = "Billing Provider Detail" Then
        ElseIf RptName.Trim = "Billing Provider Summary" Then
        ElseIf RptName.Trim = "Billing VR Report for PA" Then
        ElseIf RptName.Trim = "Billing VR Report for SE" Then
        ElseIf RptName.Trim = "Objectives With No Progress" Then
        ElseIf RptName.Trim = "Progress Factor Report by Staff" Then
        ElseIf RptName.Trim = "Status of Progress Notes" Then
        ElseIf RptName.Trim = "Training and Service Objectives by Unit" Then
        ElseIf RptName.Trim = "ISP Customization Guide" Then
        ElseIf RptName.Trim = "Master Plan Folders" Then
        ElseIf RptName.Trim = "Personal(Goals)" Then
        ElseIf RptName.Trim = "Objectives(Report)" Then
        ElseIf RptName.Trim = "Daily(Schedule)" Then
        ElseIf RptName.Trim = "Daily Staff Schedule" Then
        ElseIf RptName.Trim = "Master(Schedule)" Then
        ElseIf RptName.Trim = "Schedule(Compliance)" Then
        ElseIf RptName.Trim = "Staff Master Schedule" Then
        ElseIf RptName.Trim = "Supervisor() 's Master Schedule" Then
        ElseIf RptName.Trim = "Billing Codes Listing" Then
        ElseIf RptName.Trim = "Billing Funding/Service Codes" Then
        ElseIf RptName.Trim = "Restriction of Rights Report" Then
        ElseIf RptName.Trim = "Suggested(Objectives)" Then
        ElseIf RptName.Trim = "ID(Sheet)" Then
        ElseIf RptName.Trim = "DSM-IV Diagnoses" Then
        ElseIf RptName.Trim = "Logins by Hour and Username" Then
        ElseIf RptName.Trim = "Review of Permissions Granted" Then
        ElseIf RptName.Trim = "Current Database Logins" Then
        ElseIf RptName.Trim = "Failed(Logins)" Then
        ElseIf RptName.Trim = "Usage(Matrix)" Then
        ElseIf RptName.Trim = "Security(Roles)" Then
        ElseIf RptName.Trim = "Behavior Data Form - Targeted" Then
        ElseIf RptName.Trim = "Behavior Data Form - Non-Targeted" Then
        ElseIf RptName.Trim = "Usage(Detail)" Then
        ElseIf RptName.Trim = "Review(Word)" Then
        ElseIf RptName.Trim = "Review(WP)" Then
        ElseIf RptName.Trim = "Restraint(Debriefing)" Then
        ElseIf RptName.Trim = "Restraint House Report" Then
        ElseIf RptName.Trim = "Restraint House Summary Report" Then
        ElseIf RptName.Trim = "Team Summary Report" Then
        ElseIf RptName.Trim = "Institutional Summary Report" Then
        ElseIf RptName.Trim = "Daily(Census)" Then
        ElseIf RptName.Trim = "Daily Census Recording Sheets" Then
        ElseIf RptName.Trim = "Nursing Care Plans" Then
            CliNcpRpt()
        ElseIf RptName.Trim = "Face Sheet" Then
            'wp2use = "WORDPERFECT"
            FaceSheet()
        ElseIf RptName.Trim = "Service(Objectives)" Then
        ElseIf RptName.Trim = "Service Notes Summary" Then
        ElseIf RptName.Trim = "Training Objective Listing (Word)" Then
            ObjList2(RptQuery)
        ElseIf RptName.Trim = "Training Objective Listing (WP)" Then
        ElseIf RptName.Trim = "Data Collection Form (Word)" Then
            WdDtFrm2(RptQuery)
        ElseIf RptName.Trim = "Data Collection Form (WP)" Then
        ElseIf RptName.Trim = "Recommendations()" Then
        ElseIf RptName.Trim = "Progress(Notes(WP))" Then
        ElseIf RptName.Trim = "Progress Notes Summary (WP)" Then
        ElseIf RptName.Trim = "Progress(Notes(Word))" Then
        ElseIf RptName.Trim = "Progress Notes Summary (Word)" Then
            PnSuWord(RptQuery)
        End If

    End Sub 'ActionOnOkClick
    Friend Sub ActionOn_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        ds_ppsRepo.Clear()
        ds_ppsRepo.Dispose()
        ds_ppsRepo = Nothing
        da_ppsRepo.Dispose()
        da_ppsRepo = Nothing

    End Sub 'ActionOnCancelClick

    Friend Sub ActionOn_DomBox_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oReportScreen
            If .DomBox.Items(.DomBox.SelectedIndex).ToLower.Trim = "other domain" Or _
            .DomBox.Items(.DomBox.SelectedIndex).ToLower.Trim = "one domain" Then
                .Label13.Visible = True
                .Label13.Text = "Select Domain"
                .SelDom.Visible = True
                .SelDom.Enabled = True
            ElseIf .DomBox.Items(.DomBox.SelectedIndex).ToLower.Trim = "all domains" Then
                .Label13.Visible = False
                .SelDom.Visible = False
                .SelDom.Enabled = False
                DomainName = ""
            End If
            FillProgLibrary()
        End With 'oReportScreen

    End Sub 'ActionOnDomBox_SelectedIndexChanged

    Friend Sub ActionOn_StaffBox_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oReportScreen
            If .StaffBox.Items(.StaffBox.SelectedIndex).ToLower.Trim = "other staff" Or _
            .StaffBox.Items(.StaffBox.SelectedIndex).ToLower.Trim = "one staff" Then
                .Label6.Visible = True
                .SelStaff.Visible = True
                .SelStaff.Enabled = True
            ElseIf .StaffBox.Items(.StaffBox.SelectedIndex).ToLower.Trim = "all staff" Then
                .Label6.Visible = False
                .SelStaff.Visible = False
                .SelStaff.Enabled = False
            Else
                .Label6.Visible = False
                .SelStaff.Visible = False
                .SelStaff.Enabled = False
            End If
        End With 'oReportScreen

    End Sub 'ActionOnStaffBox_SelectedIndexChanged

    Friend Sub ActionOn_CliBox_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        Dim cap4 As String = ""
        Dim da_oList As New OdbcDataAdapter
        Dim ds_oList As New DataSet
        Dim oList_Connection As New OdbcConnection(strconn)
        Dim oList_Cmd As OdbcCommand

        With oReportScreen

            RedimensionAllObj()

            .Selected_Obj.Refresh()
            .Unselected_Obj.Refresh()
            SelectedObjCount = 0
            ReferToOne = "One " + ReferToCli
            ReferToOther = "Other " + ReferToCli
            If ReferToOne = "One Person" Or ReferToOther = "Other Person" Then
                ReferToAll = "All People"
            Else
                ReferToAll = "All " + mkplural(ReferToCli)
            End If
            If .CliBox.Items(.CliBox.SelectedIndex).tolower.trim = ReferToOne.ToLower.Trim Or _
            .CliBox.Items(.CliBox.SelectedIndex).tolower.trim = ReferToOther.ToLower.Trim Then
                ClientKey = 0
                cap4 = "Select "
                .Label4.Text = cap4 + ReferToCli
                .Label4.Visible = True
                .SelCli.Visible = True
                .SelCli.Enabled = True
                If SelectorArray(0).byPlanFolder Then
                    .PlanCombo.Enabled = True
                End If
                If SelectorArray(0).byServObj Then
                    .ObjBox.Enabled = True
                End If
                If RptName.IndexOf(ReferToCP) >= 0 Then
                    .Label20.Text = "Select Care Plan"
                    .Label20.Visible = True
                    .SelPlan.Visible = True
                    .PlanBox.Enabled = True
                End If
                If RptName = "Behavior Support Plan" And multibhvplans Then
                    Try
                        oList_Connection.Open()
                        oList_Cmd = oList_Connection.CreateCommand
                    Catch ex As Exception
                        MsgBox("Error:  Unable to open connection for objective table" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
                    End Try
                    Dim BPq As String = "select behavobjno,behavtitle,bhvpln_key from bhvplans where bhvplans.client_key=" + ClientKey.ToString.Trim
                    Try
                        oList_Cmd.CommandText = BPq
                        da_oList.SelectCommand = oList_Cmd
                        da_oList.Fill(ds_oList, "objectiv")
                    Catch ex As Exception
                        MsgBox("Error executing:  " + BPq.Trim + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                        ReDim SelectedObjArray(0)
                        SelectedObjArray(0).Title = ""
                        SelectedObjArray(0).ObjNo = ""
                        SelectedObjArray(0).Key = 0
                    End Try
                    If ds_oList.Tables(0).Rows.Count > 0 Then 'oBP.eof Then
                        ReDim bhvPlans(ds_oList.Tables(0).Rows.Count - 1)
                        Dim bpcount As Integer = 0
                        For bpcount = 0 To ds_oList.Tables(0).Rows.Count - 1
                            bpcount = bpcount + 1
                            bhvPlans(bpcount).BehavObjNo = ds_oList.Tables(0).Rows(bpcount)(0)
                            bhvPlans(bpcount).BehavTitle = ds_oList.Tables(0).Rows(bpcount)(1)
                            bhvPlans(bpcount).BhvPln_Key = ds_oList.Tables(0).Rows(bpcount)(2)
                        Next
                        If bpcount = 0 Then
                            bhvPlanSelectedKey = bhvPlans(0).BhvPln_Key
                            .Label20.Visible = False
                            .SelPlan.Visible = False
                            .SelPlan.Enabled = False
                        Else
                            .Label20.Text = "Select Behavior Plan"
                            .Label20.Visible = True
                            .SelPlan.Visible = True
                            .SelPlan.Enabled = True
                            .SelPlan.Items.Clear()
                            Dim z As Integer
                            For z = 0 To bhvPlans.GetUpperBound(0)
                                .SelPlan.Items.Add(bhvPlans(z).BehavObjNo.Trim + " " + bhvPlans(z).BehavTitle.Trim)
                            Next
                            SelPlanRowSource = "bhvPlans"
                        End If
                    Else
                        bhvPlanSelectedKey = 0
                        .Label20.Visible = False
                        .SelPlan.Visible = False
                        .SelPlan.Enabled = False
                        ReDim SelectedObjArray(0)
                        SelectedObjArray(0).Title = ""
                        SelectedObjArray(0).ObjNo = ""
                        SelectedObjArray(0).Key = 0
                    End If
                    Try
                        oList_Connection.Close()
                    Catch ex As Exception
                        MsgBox("Error: Unable to close connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Close Connection")
                    End Try
                End If
            ElseIf .CliBox.Items(.CliBox.SelectedIndex).ToLower.Trim = ReferToAll.ToLower.Trim Then
                ClientKey = 0
                .Label4.Visible = False
                .SelCli.Visible = False
                .SelCli.Enabled = False
                If SelectorArray(0).byServObj Then
                    If RptName.ToLower.Trim = "service notes summary" Then
                    Else
                        '.ObjBox.SelectedIndex = -1
                        .ObjBox.Enabled = False
                        .Label8.Visible = False
                        .SelObj.Enabled = False
                        .SelObj.Visible = False
                    End If
                End If
                If .ObjBox.Visible Then
                    .ObjBox.SelectedIndex = 0
                    '.ObjBox.InteractiveChange()  'Should happen by setting the selectedindex
                End If
            Else
                ClientKey = openclikey
                If SelectorArray(0).byServObj Then
                    .ObjBox.Enabled = True
                End If
            End If
        End With 'oReportScreen

    End Sub 'ActionOnCliBox_SelectedIndexChanged

    Friend Sub ActionOn_SelStaff_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        StaffKey = allStaff(oReportScreen.SelStaff.SelectedIndex).StaffKey

    End Sub 'ActionOnSelStaff_SelectedIndexChanged

    Friend Sub ActionOn_SelCli_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        Dim dog As Integer
        Dim da_BP As New OdbcDataAdapter
        Dim ds_BP As New DataSet
        Dim BP_Connection As New OdbcConnection(strconn)
        Dim BP_Cmd As OdbcCommand

        With oReportScreen
            ClientKey = allClient(.SelCli.SelectedIndex).clikey
            '.ObjBox.interactivechange()  'Should happen by setting the SelectedIndex
            If .ObjBox.Items.Count > 0 Then
                .ObjBox.SelectedIndex = 0
            End If
            If SelectorArray(0).byPlanFolder Then
                PopulatePlans()
                .PlCombo.Items.Clear()
                If PlComboRowSource = "AllPlace" Then
                    For dog = 0 To AllPlace.GetUpperBound(0)
                        .PlCombo.Items.Add(AllPlace(dog))
                    Next
                ElseIf PlComboRowSource = "DiscipRay" Then
                    For dog = 0 To DiscipRay.GetUpperBound(0)
                        .PlCombo.Items.Add(DiscipRay(dog))
                    Next
                ElseIf PlComboRowSource = "RptTblNames" Then
                    For dog = 0 To RptTblNames.GetUpperBound(0)
                        .PlCombo.Items.Add(RptTblNames(dog).TableName)
                    Next
                End If
            End If
            If RptName = "Behavior Support Plan" And multibhvplans Then
                Try
                    BP_Connection.Open()
                    BP_Cmd = BP_Connection.CreateCommand
                Catch ex As Exception
                    MsgBox("Error:  Unable to open connection for bhvplans table" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
                End Try
                Dim BPq As String = "select objno as behavobjno, title as behavtitle, bhvpln_key from bhvplans where bhvplans.client_key=" + ClientKey.ToString.Trim
                Try
                    BP_Cmd.CommandText = BPq
                    da_BP.SelectCommand = BP_Cmd
                    da_BP.Fill(ds_BP, "bhvplans")
                Catch ex As Exception
                    ReDim bhvPlans(0)
                    bhvPlans(0).BehavTitle = ""
                    bhvPlans(0).BehavObjNo = ""
                    bhvPlans(0).BhvPln_Key = 0
                End Try
                If ds_BP.Tables(0).Rows.Count > 0 Then
                    Dim bpcount As Integer = 0
                    For bpcount = 0 To ds_BP.Tables(0).Rows.Count - 1
                        bhvPlans(bpcount).BehavObjNo = ds_BP.Tables(0).Rows(bpcount)(0)
                        bhvPlans(bpcount).BehavTitle = ds_BP.Tables(0).Rows(bpcount)(1)
                        bhvPlans(bpcount).BhvPln_Key = ds_BP.Tables(0).Rows(bpcount)(2)
                    Next
                    If bpcount = 0 Then
                        bhvPlanSelectedKey = bhvPlans(0).BhvPln_Key
                        .Label20.Visible = False
                        .SelPlan.Visible = False
                        .SelPlan.Enabled = False
                    Else
                        .Label20.Text = "Select Behavior Plan"
                        .SelPlan.Items.Clear()
                        For dog = 0 To bhvPlans.GetUpperBound(0)
                            .SelPlan.Items.Add(bhvPlans(dog).BehavObjNo.Trim + " " + bhvPlans(dog).BehavTitle)
                        Next
                        .Label20.Visible = True
                        .SelPlan.Visible = True
                        .SelPlan.Enabled = True
                        SelPlanRowSource = "bhvPlans"
                    End If
                Else
                    bhvPlanSelectedKey = 0
                    ReDim bhvPlans(0)
                    bhvPlans(0).BehavTitle = ""
                    bhvPlans(0).BehavObjNo = ""
                    bhvPlans(0).BhvPln_Key = 0
                    .Label20.Visible = False
                    .SelPlan.Visible = False
                    .SelPlan.Enabled = False
                End If
            End If
            If RptName = "Objectives Report" Or RptName.IndexOf("Training Objective Listing") >= 0 Then
                Try
                    BP_Connection.Open()
                    BP_Cmd = BP_Connection.CreateCommand
                Catch ex As Exception
                    MsgBox("Error:  Unable to open connection for bhvplans table" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
                End Try
                If Not RptName = "Service Notes Summary" Then
                    RedimensionAllObj()
                End If
                ReDim UnSelectedObjArray(AllObj.GetUpperBound(0))
                For dog = 1 To AllObj.GetUpperBound(0)
                    UnSelectedObjArray(dog).Title = AllObj(dog).Title
                    UnSelectedObjArray(dog).ObjNo = AllObj(dog).ObjNo
                    UnSelectedObjArray(dog).Table = "OBJECTIV"
                    UnSelectedObjArray(dog).KeyName = "obj_key"
                    UnSelectedObjArray(dog).Key = AllObj(dog).Key
                Next
                ReDim SelectedObjArray(0)
                .Selected_Obj.SelectedIndex = 0
            End If
            If RptName = "Service Notes Summary" Then
                'do getconn
                '      oServNote = CreateObject("ADODB.Recordset")
                '      oServNote.ActiveConnection = oConnection
                '      oServNote.CacheSize = 255
                '      oServNote.Open("select distinct objno, title from servobj where client_key = " + LTrim(Str(.ClientKey)), , 0, 1)
                'For Each Error In oConnection.Errors
                '  if Error.Number <> 0
                '    elog=elog+Error.Description+" (Error #"+ltrim(str(Error.Number,14))+")"+chr(13)+chr(10)
                '          End If
                'Next Error
                '      If "" <> elog Then
                '          timedmessage(elog)
                '      End If
                'hc=set("COMPATIBLE")
                'set compatible off
                '      z = 1
                'dimension .allservices[1]
                '.allservices[1]=""
                '      Do While Not oServNote.eof
                '  dimension .allservices[z]
                '          .allservices([z] = Trim(oServNote.fields("objno").value) + ":" + Trim(oServNote.fields("title").value))
                '          oServNote.MoveNext()
                '          z = z + 1
                '          enddo()
                '          oServNote.Close()
                '          oServNote = ""
                '.SelObj.rowsource = '.allservices'
                '          .SelObj.requery()
                'do dropconn
            End If
        End With 'oReportScreen

    End Sub 'ActionOnSelCli_SelectedIndexChanged

    Private Sub LoadComboBoxes()
        Dim moose As Integer
        Dim ConnOpen As Boolean = False
        Dim da_Stuff As New OdbcDataAdapter
        Dim ds_Stuff As New DataSet
        Dim Stuff_Connection As New OdbcConnection(strconn)
        Dim Stuff_Cmd As OdbcCommand
        With oReportScreen
            .SelStaff.Items.Clear()
            For moose = 0 To allStaff.GetUpperBound(0)
                .SelStaff.Items.Add(allStaff(moose).StaffName)
            Next
            .SelCli.Items.Clear()
            For moose = 0 To allClient.GetUpperBound(0)
                .SelCli.Items.Add(allClient(moose).clifull)
            Next
            .SelDom.Items.Clear()
            If Not alldomain Is Nothing Then
                For moose = 0 To alldomain.GetUpperBound(0)
                    .SelDom.Items.Add(alldomain(moose))
                Next
            End If
            If permitted("AI", "SELECT") Then
                If Not ConnOpen Then
                    Try
                        Stuff_Connection.Open()
                        Stuff_Cmd = Stuff_Connection.CreateCommand
                        ConnOpen = True
                    Catch ex As Exception
                        MsgBox("Error:  Unable to open connection for bhvplans table" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
                    End Try
                End If
                Dim AIq As String = "select distinct(location) from ai"
                Try
                    Stuff_Cmd.CommandText = AIq
                    da_Stuff.SelectCommand = Stuff_Cmd
                    da_Stuff.Fill(ds_Stuff, "ai")
                Catch ex As Exception
                    MsgBox("Unable to execute " + AIq + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                End Try
                If ds_Stuff.Tables("ai").Rows.Count > 0 Then
                    ReDim aiLocs(ds_Stuff.Tables("ai").Rows.Count - 1)
                    For moose = 0 To ds_Stuff.Tables("ai").Rows.Count - 1
                        aiLocs(moose) = ds_Stuff.Tables("ai").Rows(moose)(0)
                    Next
                End If
                .LuCombo.Items.Clear()
                If Not aiLocs Is Nothing Then
                    For moose = 0 To aiLocs.GetUpperBound(0)
                        .LuCombo.Items.Add(aiLocs(moose))
                    Next
                End If
            End If

        End With
        If ConnOpen Then
            Try
                Stuff_Connection.Close()
                ds_Stuff.Clear()
                ds_Stuff.Dispose()
                da_Stuff.Dispose()
                ConnOpen = False
            Catch ex As Exception

            End Try
        End If
    End Sub

    Friend Sub ActionOn_ObjBox_SelectedIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs)

        Dim cap8 As String
        Dim ox As Integer
        Dim ConnOpen As Boolean = False
        Dim da_Stuff As New OdbcDataAdapter
        Dim ds_Stuff As New DataSet
        Dim Stuff_Connection As New OdbcConnection(strconn)
        Dim Stuff_Cmd As OdbcCommand

        With oReportScreen
            If .ObjBox.Items(.ObjBox.SelectedIndex).ToLower.Trim = "one assessment" Then
                cap8 = "Assessment Title "
                .Label8.Text = cap8
                .Label8.Visible = True
                .SelObj.Visible = True
                .SelObj.Enabled = True
                .SelObj.Items.Clear()
                For ox = 0 To allAssess.GetUpperBound(0)
                    .SelObj.Items.Add(allAssess(ox).Assessment)
                Next
            ElseIf .ObjBox.Items(.ObjBox.SelectedIndex).ToLower.Trim = "all assessments" Then
                .Label8.Visible = False
                .SelObj.Visible = False
                .SelObj.Enabled = False
            ElseIf .ObjBox.Items(.ObjBox.SelectedIndex).ToLower.Trim = "other objective" Or _
            .ObjBox.Items(.ObjBox.SelectedIndex).ToLower.Trim = "one objective" Then
                .Label12.Visible = False
                .ReviewCombo.Visible = False
                If SelectorArray(0).byDate Or SelectorArray(0).byDateRange Then
                    .Label2.Visible = True
                    .DateFrom.Visible = True
                    .DateFrom.Enabled = True
                End If
                If SelectorArray(0).byDateRange Then
                    .Label3.Visible = True
                    .DateTo.Visible = True
                    .DateTo.Enabled = True
                End If
                If SelectorArray(0).FillDates Or _
                (SelectorArray(0).byServObj And _
                RptName.ToLower.Trim = "progress notes" Or _
                RptName.ToLower.Trim = "progress notes (") Then
                    .Check7.Checked = True
                    .Check7.Visible = True
                End If
                cap8 = "Select "
                .Label8.Text = cap8 + ReferToObj
                .Label8.Visible = True
                .SelObj.Visible = True
                .SelObj.Enabled = True
                .Label22.Visible = False
                .Label23.Visible = False
                .Unselected_Obj.Visible = False
                .Selected_Obj.Visible = False
                .SelectedObjLabel.Visible = False
                .Select_This_Obj.Visible = False
                .Unselect_This_Obj.Visible = False
                RedimensionAllObj()
            ElseIf .ObjBox.Items(.ObjBox.SelectedIndex).ToLower.Trim = "all objectives" Then
                .Label12.Visible = False
                .Label22.Visible = False
                .Label23.Visible = False
                .ReviewCombo.Visible = False
                If SelectorArray(0).byDate Or SelectorArray(0).byDateRange Then
                    .Label2.Visible = True
                    .DateFrom.Visible = True
                    .DateFrom.Enabled = True
                End If
                If SelectorArray(0).byDateRange Then
                    .Label3.Visible = True
                    .DateTo.Visible = True
                    .DateTo.Enabled = True
                End If
                If SelectorArray(0).FillDates Or _
                (SelectorArray(0).byServObj And _
                RptName.ToLower.Trim = "progress notes" Or _
                RptName.ToLower.Trim = "progress notes (") Then
                    .Check7.Checked = True
                    .Check7.Visible = True
                End If
                .Label8.Visible = False
                .SelObj.Visible = False
                .SelObj.Enabled = False
                .Unselected_Obj.Visible = False
                .Selected_Obj.Visible = False
                .SelectedObjLabel.Visible = False
                .Select_This_Obj.Visible = False
                .Unselect_This_Obj.Visible = False
            ElseIf .ObjBox.Items(.ObjBox.SelectedIndex).ToLower.Trim = "selected objectives" Then
                .Label12.Visible = False
                .Label22.Visible = False
                .Label23.Visible = False
                .ReviewCombo.Visible = False
                If SelectorArray(0).byDate Or SelectorArray(0).byDateRange Then
                    .Label2.Visible = True
                    .DateFrom.Visible = True
                    .DateFrom.Enabled = True
                End If
                If SelectorArray(0).byDateRange Then
                    .Label3.Visible = True
                    .DateTo.Visible = True
                    .DateTo.Enabled = True
                End If
                If SelectorArray(0).FillDates Or _
                (SelectorArray(0).byServObj And _
                RptName.ToLower.Trim = "progress notes" Or _
                RptName.ToLower.Trim = "progress notes (") Then
                    .Check7.Checked = True
                    .Check7.Visible = True
                End If
                If SelectedObjCount < 1 Then
                    If Not ConnOpen Then
                        Try
                            Stuff_Connection.Open()
                            Stuff_Cmd = Stuff_Connection.CreateCommand
                            ConnOpen = True
                        Catch ex As Exception
                            MsgBox("Error:  Unable to open connection for bhvplans table" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
                        End Try

                    End If
                    Dim objquery As String = "select objno, progtitle, obj_key from objectiv where objectiv.is_current=1 and objectiv.client_key = " + ClientKey.ToString.Trim + " order by objectiv.objno,objectiv.progtitle"
                    'wc = StrToFile(objquery, "sql.log", True)
                    Try
                        Stuff_Cmd.CommandText = objquery
                        da_Stuff.SelectCommand = Stuff_Cmd
                        da_Stuff.Fill(ds_Stuff, "objectiv")
                    Catch ex As Exception
                        MsgBox("Unable to execute " + objquery + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                    End Try
                    RedimensionAllObj()
                    ReDim UnSelectedObjArray(AllObj.GetUpperBound(0))
                    For ox = 0 To AllObj.GetUpperBound(0)
                        UnSelectedObjArray(ox).Title = AllObj(ox).Title
                        UnSelectedObjArray(ox).Program = AllObj(ox).Program
                        UnSelectedObjArray(ox).Table = "OBJECTIV"
                        UnSelectedObjArray(ox).KeyName = "obj_key"
                        UnSelectedObjArray(ox).Key = AllObj(ox).Key
                    Next
                    If glCustomCalif And _
                    (Proc2Run.ToUpper.Trim = "OBJMAIN" Or _
                    Proc2Run.ToLower.Trim = "objrptword" Or _
                    Proc2Run.ToUpper.Trim = "OBJLIST2") Then
                        Dim bhvquery As String = "select btargets.objno, rtrim(bhvplans.title)+' ('+rtrim(btargets.type)+')' as title, btargets.btarget_key from btargets join bhvplans on btargets.bhvpln_key=bhvplans.bhvpln_key where is_current=1 and btargets.client_key = "
                        bhvquery = bhvquery + ClientKey.ToString.Trim + " order by btargets.objno,bhvplans.title,btargets.type"
                        Try
                            Stuff_Cmd.CommandText = bhvquery
                            da_Stuff.SelectCommand = Stuff_Cmd
                            da_Stuff.Fill(ds_Stuff, "btargets")
                        Catch ex As Exception
                            MsgBox("Unable to execute " + bhvquery + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                        End Try
                        If ds_Stuff.Tables("btargets").Rows.Count > 0 Then
                            Dim rayKounter As Integer
                            If UnSelectedObjArray(0).Title = "<no objectives found>" Then
                                rayKounter = 0
                                ReDim UnSelectedObjArray(ds_Stuff.Tables("btargets").Rows.Count - 1)
                            Else
                                rayKounter = UnSelectedObjArray.GetUpperBound(0)
                                ReDim Preserve UnSelectedObjArray(UnSelectedObjArray.GetUpperBound(0) + ds_Stuff.Tables("btargets").Rows.Count - 1)
                            End If
                            For ox = 0 To ds_Stuff.Tables("btargets").Rows.Count - 1
                                UnSelectedObjArray(rayKounter).Title = ds_Stuff.Tables("btargets").Rows(ox)(0).trim + " " + ds_Stuff.Tables("btargets").Rows(ox)(1)
                                UnSelectedObjArray(rayKounter).ObjNo = ds_Stuff.Tables("btargets").Rows(ox)(0)
                                UnSelectedObjArray(rayKounter).Table = "BTARGETS"
                                UnSelectedObjArray(rayKounter).KeyName = "btarget_key"
                                UnSelectedObjArray(rayKounter).Key = ds_Stuff.Tables("btargets").Rows(ox)(2)
                                rayKounter = rayKounter + 1
                            Next
                        End If
                    End If
                    ReDim SelectedObjArray(0)
                    SelectedObjArray(0).Title = ""
                    SelectedObjArray(0).ObjNo = ""
                    SelectedObjArray(0).Key = 0
                    .Selected_Obj.Refresh()
                    .Unselected_Obj.Refresh()
                End If
                .Label8.Visible = False
                .SelObj.Visible = False
                .SelObj.Enabled = False
                .Label22.Visible = False
                .Label23.Visible = False
                Dim cat As Integer
                .Unselected_Obj.Items.Clear()
                Try
                    For cat = 0 To UnSelectedObjArray.GetUpperBound(0)
                        .Unselected_Obj.Items.Add(UnSelectedObjArray(cat).Title)
                    Next
                Catch ex As Exception
                End Try
                .Selected_Obj.Items.Clear()
                Try
                    For cat = 0 To SelectedObjArray.GetUpperBound(0)
                        .Selected_Obj.Items.Add(SelectedObjArray(cat).Title)
                    Next
                Catch ex As Exception
                End Try
                .Unselected_Obj.Visible = True
                .Selected_Obj.Visible = True
                .SelectedObjLabel.Visible = True
                .Select_This_Obj.Visible = True
                .Unselect_This_Obj.Visible = True
            ElseIf .ObjBox.Items(.ObjBox.SelectedIndex).ToLower.Trim = "previously generated" Then
                .Label8.Visible = False
                .SelObj.Visible = False
                .SelObj.Enabled = False
                .Unselected_Obj.Visible = False
                .Selected_Obj.Visible = False
                .SelectedObjLabel.Visible = False
                .Select_This_Obj.Visible = False
                .Unselect_This_Obj.Visible = False
                .Label2.Visible = False
                .DateFrom.Visible = False
                .DateFrom.Enabled = False
                .Label3.Visible = False
                .DateTo.Visible = False
                .DateTo.Enabled = False
                If SelectorArray(0).FillDates Or _
                (SelectorArray(0).byServObj And _
                RptName.ToLower.Trim = "progress notes" Or _
                RptName.ToLower.Trim = "progress notes (") Then
                    .Check7.Checked = False
                    .Check7.Visible = False
                End If
                .Label22.Visible = True
                .Label23.Visible = True
                .Label12.Top = Label12Top + 20
                .Label12.Width = 170
                .Label12.Left = 20
                .Label12.Text = "Progress Notes"
                .Label12.Visible = True
                LoadPrevProgNotes()
                .ReviewCombo.Visible = True
                .ReviewCombo.Enabled = True
                .ReviewCombo.Items.Clear()
                For ox = 0 To PrevProgNotes.GetUpperBound(0)
                    .ReviewCombo.Items.Add(PrevProgNotes(ox).DocTitle)
                Next
            ElseIf .ObjBox.Items(.ObjBox.SelectedIndex).ToLower.Trim = "other note" Or _
            .ObjBox.Items(.ObjBox.SelectedIndex).ToLower.Trim = "one note" Then
                cap8 = "Select "
                .Label8.Text = cap8 + ReferToObj
                .Label8.Visible = True
                .SelObj.Visible = True
                .SelObj.Enabled = True
                Dim objquery As String = "select distinct objno, title as progtitle from servobj"
                Dim BlankDate As Date = #1/1/1900#
                If Not ConnOpen Then
                    Try
                        Stuff_Connection.Open()
                        Stuff_Cmd = Stuff_Connection.CreateCommand
                        ConnOpen = True
                    Catch ex As Exception
                        MsgBox("Error:  Unable to open connection for bhvplans table" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
                    End Try
                End If
                If .CliBox.SelectedValue.tolower.indexof("all") >= 0 Then
                    objquery = objquery + " WHERE SERVOBJ.COMPLETED <> " + BlankDate.ToString.Trim + " ORDER BY OBJNO, TITLE"
                Else
                    objquery = objquery + " where servobj.client_key = " + ClientKey.ToString.Trim
                    objquery = objquery + " and servobj.completed <> " + BlankDate.ToString.Trim + " ORDER BY OBJNO, TITLE"
                End If
                Try
                    Stuff_Cmd.CommandText = objquery
                    da_Stuff.SelectCommand = Stuff_Cmd
                    da_Stuff.Fill(ds_Stuff, "servobj")
                Catch ex As Exception
                    MsgBox("Unable to execute " + objquery + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                End Try
                If Not RptName.Trim = "Service Notes Summary" Then
                    RedimensionAllObj()
                End If
            ElseIf .ObjBox.Items(.ObjBox.SelectedIndex).ToLower.Trim = "all notes" Then
                .Label8.Visible = False
                .SelObj.Visible = False
                .SelObj.Enabled = False
            End If
            If RptName = "Service Notes Summary" Then
                If Not ConnOpen Then
                    Try
                        Stuff_Connection.Open()
                        Stuff_Cmd = Stuff_Connection.CreateCommand
                        ConnOpen = True
                    Catch ex As Exception
                        MsgBox("Error:  Unable to open connection for bhvplans table" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
                    End Try
                End If
                Dim Servq As String = "select distinct objno, title from servobj where client_key = " + ClientKey.ToString.Trim
                Try
                    Stuff_Cmd.CommandText = Servq
                    da_Stuff.SelectCommand = Stuff_Cmd
                    da_Stuff.Fill(ds_Stuff, "servobj")
                Catch ex As Exception
                    MsgBox("Unable to execute " + Servq + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                End Try
                If ds_Stuff.Tables("servobj").Rows.Count > 0 Then
                    ReDim AllServices(ds_Stuff.Tables("servobj").Rows.Count - 1)
                    For ox = 0 To ds_Stuff.Tables("servobj").Rows.Count - 1
                        AllServices(ox) = ds_Stuff.Tables("servobj").Rows(ox)(0).Trim + ":" + ds_Stuff.Tables("servobj").Rows(ox)(1).Trim
                    Next
                End If
                .SelObj.Items.Clear()
                For ox = 0 To AllServices.GetUpperBound(0)
                    .SelObj.Items.Add(AllServices(ox))
                Next
            End If
        End With 'oReportScreen

        If ConnOpen Then
            Try
                Stuff_Connection.Close()
                ds_Stuff.Clear()
                ds_Stuff.Dispose()
                da_Stuff.Dispose()
                ConnOpen = False
            Catch ex As Exception
                'No Action Taken
            End Try
        End If

    End Sub 'ActionOnObjBox_SelectedIndexChanged

    Private Sub LoadPrevProgNotes()

        Dim ConnOpen As Boolean = False
        Dim da_Stuff As New OdbcDataAdapter
        Dim ds_Stuff As New DataSet
        Dim Stuff_Connection As New OdbcConnection(strconn)
        Dim Stuff_Cmd As OdbcCommand
        Dim buzzard As Integer

        With oReportScreen
            If permitted("SIGNEDDOCS", "SELECT") Then
                If Not ConnOpen Then
                    Try
                        Stuff_Connection.Open()
                        Stuff_Cmd = Stuff_Connection.CreateCommand
                        ConnOpen = True
                    Catch ex As Exception
                        MsgBox("Error:  Unable to open connection for SIGNEDDOCS table" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
                    End Try
                End If
                Dim wc As String
                If ClientKey > 0 Then
                    wc = " WHERE client_key = " + ClientKey.ToString.Trim
                Else
                    wc = " WHERE client_key = " + openclikey.ToString.Trim
                End If
                If "training objective listing (word)" = RptName.ToLower.Trim Then
                    wc = wc + " AND repotype='TObj List'"
                ElseIf "objectives report (word)" = RptName.ToLower.Trim Then
                    wc = wc + " AND repotype='Obj Report'"
                ElseIf "progress notes (word)" = RptName.ToLower.Trim Then
                    wc = wc + " AND repotype='Progress Note'"
                End If
                Dim Docq As String = "SELECT DOCTITLE, DDATE, DOCTYPE, DOCUMENT_KEY FROM SIGNEDDOCS" + wc
                Try
                    Stuff_Cmd.CommandText = Docq
                    da_Stuff.SelectCommand = Stuff_Cmd
                    da_Stuff.Fill(ds_Stuff, "signeddocs")
                Catch ex As Exception
                    MsgBox("Unable to execute " + Docq + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                End Try
                If ds_Stuff.Tables("signeddocs").Rows.Count > 0 Then
                    ReDim PrevProgNotes(ds_Stuff.Tables("signeddocs").Rows.Count - 1)
                    For buzzard = 0 To ds_Stuff.Tables("signeddocs").Rows.Count - 1
                        PrevProgNotes(buzzard).DocTitle = ds_Stuff.Tables("signeddocs").Rows(buzzard)(0).Trim
                        PrevProgNotes(buzzard).Ddate = ds_Stuff.Tables("signeddocs").Rows(buzzard)(1)
                        PrevProgNotes(buzzard).DocType = ds_Stuff.Tables("signeddocs").Rows(buzzard)(2).trim
                        PrevProgNotes(buzzard).DocumentKey = ds_Stuff.Tables("signeddocs").Rows(buzzard)(3)
                    Next
                Else
                    ReDim PrevProgNotes(0)
                    PrevProgNotes(0).DocTitle = ""
                    PrevProgNotes(0).DocType = ""
                    PrevProgNotes(0).DocumentKey = 0
                    PrevProgNotes(0).Ddate = #1/1/1900#
                End If
                .ReviewCombo.Items.Clear()
                For buzzard = 0 To PrevProgNotes.GetUpperBound(0)
                    .ReviewCombo.Items.Add(PrevProgNotes(buzzard).DocTitle)
                Next
            End If
        End With 'oReportScreen

        If ConnOpen Then
            Try
                Stuff_Connection.Close()
                ds_Stuff.Clear()
                ds_Stuff.Dispose()
                da_Stuff.Dispose()
                ConnOpen = False
            Catch ex As Exception
                'No Action Taken
            End Try
        End If

    End Sub

    Friend Sub ActionOn_KeyBox_SelectedIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs)

        With oReportScreen
            If .KeyBox.Items(.KeyBox.SelectedIndex).ToLower.Trim = "one table" Then
                .Label12.Visible = True
                .Label12.Text = "Select One"
                .ProgBox.Visible = True
                .ProgBox.Enabled = True
                .ProgBox.Items.Clear()
                Dim tuna As Integer
                For tuna = 0 To RptTblNames.GetUpperBound(0)
                    .ProgBox.Items.Add(RptTblNames(tuna).TableName)
                Next
                .ProgBox.SelectedIndex = 0
            ElseIf .KeyBox.Items(.KeyBox.SelectedIndex).ToLower.Trim = "one keyword" Then
                .Label11.Visible = True
                .KeyText.Visible = True
                .KeyText.Enabled = True
                KeyWord = .KeyBox.Items(.KeyBox.SelectedIndex).ToLower.Trim
            Else
                .Label11.Visible = False
                .KeyText.Visible = False
                .KeyText.Enabled = False
                KeyWord = ""
            End If
            FillProgLibrary()
        End With 'oReportScreen

    End Sub 'ActionOnKeyBox_SelectedIndexChanged

    Friend Sub ActionOn_PlanBox_SelectedIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs)

        Dim ConnOpen As Boolean
        Dim da_Stuff As New OdbcDataAdapter
        Dim ds_Stuff As New DataSet
        Dim Stuff_Connection As New OdbcConnection(strconn)
        Dim Stuff_Cmd As OdbcCommand
        Dim oxen As Integer

        With oReportScreen
            If .PlanBox.Items(.PlanBox.SelectedIndex).ToLower.Trim = "other " + ReferToCP.ToLower.Trim Or _
            .PlanBox.Items(.PlanBox.SelectedIndex).ToLower.Trim = "one " + ReferToCP.ToLower.Trim Then
                .Label20.Visible = True
                .SelPlan.Visible = True
                .SelPlan.Enabled = True
            ElseIf .PlanBox.Items(.PlanBox.SelectedIndex).ToLower.Trim = "all " + ReferToCP.ToLower.Trim Then
                .Label20.Visible = False
                .SelPlan.Visible = False
                .SelPlan.Enabled = False
                PlanName = ""
            End If
            If Not ConnOpen Then
                Try
                    Stuff_Connection.Open()
                    Stuff_Cmd = Stuff_Connection.CreateCommand
                    ConnOpen = True
                Catch ex As Exception
                    MsgBox("Error:  Unable to open connection for SIGNEDDOCS table" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
                End Try
            End If
            Dim planquery As String = "select careplanname,careplan_key from careplan where careplan.client_key=" + ClientKey.ToString.Trim + " order by careplanname"
            Try
                Stuff_Cmd.CommandText = planquery
                da_Stuff.SelectCommand = Stuff_Cmd
                da_Stuff.Fill(ds_Stuff, "careplan")
            Catch ex As Exception
                MsgBox("Unable to execute " + planquery + Chr(13) + Chr(10) + Chr(13) + Chr(10) + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            If ds_Stuff.Tables(0).Rows.Count > 0 Then
                ReDim AllCarePlan(ds_Stuff.Tables(0).Rows.Count - 1)
                For oxen = 0 To ds_Stuff.Tables(0).Rows.Count - 1
                    AllCarePlan(oxen).CarePlanName = ds_Stuff.Tables(0).Rows(oxen)(0)
                    AllCarePlan(oxen).CarePlanKey = ds_Stuff.Tables(0).Rows(oxen)(1)
                Next
            Else
                ReDim AllCarePlan(0)
                AllCarePlan(0).CarePlanKey = 0
                AllCarePlan(0).CarePlanName = "<no " + mkplural(ReferToCP.Trim) + " found>"
            End If
            .SelPlan.Items.Clear()
            For oxen = 0 To AllCarePlan.GetUpperBound(0)
                .SelPlan.Items.Add(AllCarePlan(oxen).CarePlanName)
            Next
            .SelPlan.SelectedIndex = 0
            If ConnOpen Then
                Try
                    Stuff_Connection.Close()
                    ds_Stuff.Clear()
                    ds_Stuff.Dispose()
                    da_Stuff.Dispose()
                    ConnOpen = False
                Catch ex As Exception

                End Try
            End If
        End With 'oReportScreen

    End Sub 'ActionOnPlanBox_SelectedIndexChanged

    Friend Sub ActionOn_PlanCombo_SelectedIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs)

        With oReportScreen
            PlanKey = AllPlanFolders(.PlanCombo.SelectedIndex).PlanKey
            PlanEffective = AllPlanFolders(.PlanCombo.SelectedIndex).Effective
            GetRevisions()
        End With 'oReportScreen

    End Sub 'ActionOnPlanCombo_SelectedIndexChanged

    Friend Sub ActionOn_ProgBox_SelectedIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs)

        With oReportScreen
            If .ProgBox.Items(.ProgBox.SelectedIndex).ToLower.Trim = "other program" _
            Or .ProgBox.Items(.ProgBox.SelectedIndex).ToLower.Trim = "one program" Then
                .Label16.Visible = True
                .SelProg.Visible = True
                .SelProg.Enabled = True
            ElseIf .ProgBox.Items(.ProgBox.SelectedIndex).ToLower.Trim = "all programs" Then
                .Label16.Visible = False
                .SelProg.Visible = False
                .SelProg.Enabled = False
                ProgKey = 0
            End If
        End With 'oReportScreen

    End Sub 'ActionOnProgBox_SelectedIndexChanged

    Friend Sub ActionOn_RevisionCombo_SelectedIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs)

        RevisionKey = ThisPlanRevisions(oReportScreen.RevisionCombo.SelectedIndex).DocumentKey

    End Sub 'ActionOnRevisionCombo_SelectedIndexChanged

    Friend Sub ActionOn_SelPlan_SelectedIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs)

        If RptName.Trim = "Behavior Support Plan" And multibhvplans Then
            bhvPlanSelectedKey = Me.bhvPlans(Math.Max(0, oReportScreen.SelPlan.SelectedIndex)).BhvPln_Key
        End If

    End Sub 'ActionOnSelPlan_SelectedIndexChanged

    Friend Sub ActionOn_KeyText_LostFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        KeyWord = oReportScreen.KeyText.Text.Trim

    End Sub 'ActionOnKeyText_LostFocus

    Friend Sub ActionOn_SelProg_SelectedIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs)

        ProgKey = ProgLib(Math.Max(0, oReportScreen.SelProg.SelectedIndex)).ProgramKey

    End Sub 'ActionOnSelProg_SelectedIndexChanged

    Friend Sub ActionOn_Unselected_Obj_DoubleClick(ByVal sender As Object, ByVal e As System.EventArgs)

        If oReportScreen.Unselected_Obj.SelectedIndex >= 0 Then
            SelectObjective()
        End If

    End Sub 'ActionOnUnselected_Obj_DoubleClick

    Friend Sub ActionOn_Selected_Obj_DoubleClick(ByVal sender As Object, ByVal e As System.EventArgs)

        If oReportScreen.Selected_Obj.SelectedIndex >= 0 Then
            UnselectObjective()
        End If

    End Sub 'ActionOnSelected_Obj_DoubleClick

    Friend Sub ActionOn_Select_This_Obj_Click(ByVal sender As Object, ByVal e As System.EventArgs)

        SelectObjective()

    End Sub 'ActionOnSelect_This_Obj_Click

    Friend Sub ActionOn_Unselect_This_Obj_Click(ByVal sender As Object, ByVal e As System.EventArgs)

        UnselectObjective()

    End Sub 'ActionOnUnselect_This_Obj_Click
    Private Sub SelectObjective()

        With oReportScreen
            If .Unselected_Obj.SelectedIndex >= 0 And _
            "" <> UnSelectedObjArray(.Unselected_Obj.SelectedIndex).Title.Trim And _
            "<no objectives found>" <> UnSelectedObjArray(.Unselected_Obj.SelectedIndex).Title.Trim Then
                If SelectedObjArray(0).Key = 0 Then
                    ReDim SelectedObjArray(0)
                Else
                    ReDim Preserve SelectedObjArray(SelectedObjArray.GetUpperBound(0) + 1)
                End If
                SelectedObjArray(SelectedObjArray.GetUpperBound(0)) = UnSelectedObjArray(.Unselected_Obj.SelectedIndex)
                Dim tempray(UnSelectedObjArray.GetUpperBound(0) - 1) As struObj
                Dim crow, corn As Integer
                corn = 0
                For crow = 0 To UnSelectedObjArray.GetUpperBound(0)
                    If UnSelectedObjArray(crow).Title = SelectedObjArray(SelectedObjArray.GetUpperBound(0)).Title And _
                    UnSelectedObjArray(crow).Key = SelectedObjArray(SelectedObjArray.GetUpperBound(0)).Key Then
                    Else
                        tempray(corn) = UnSelectedObjArray(crow)
                        corn = corn + 1
                    End If
                Next
                ReDim UnSelectedObjArray(tempray.GetUpperBound(0))
                For crow = 0 To tempray.GetUpperBound(0)
                    UnSelectedObjArray(crow) = tempray(crow)
                Next
                Dim comp As New ObjTitleComparer
                SelectedObjArray.Sort(SelectedObjArray, comp)
                .Selected_Obj.Items.Clear()
                For crow = 0 To SelectedObjArray.GetUpperBound(0)
                    .Selected_Obj.Items.Add(SelectedObjArray(crow).Title)
                Next
                SelectedObjCount = crow
                .Unselected_Obj.Items.Clear()
                For crow = 0 To UnSelectedObjArray.GetUpperBound(0)
                    .Unselected_Obj.Items.Add(UnSelectedObjArray(crow).Title)
                Next
            End If
        End With 'oReportScreen
        '          nextrow = .selected_obj_Count + 1
        'declare .selected_obj_array[nextrow,5]
        '.selected_obj_array[nextrow,1]=.Unselected_Obj_Array[.Unselected_Obj.ListIndex,1]
        '.selected_obj_array[nextrow,2]=.Unselected_Obj_Array[.Unselected_Obj.ListIndex,2]
        '.selected_obj_array[nextrow,3]=.Unselected_Obj_Array[.Unselected_Obj.ListIndex,3]
        '.selected_obj_array[nextrow,4]=.Unselected_Obj_Array[.Unselected_Obj.ListIndex,4]
        '.selected_obj_array[nextrow,5]=.Unselected_Obj_Array[.Unselected_Obj.ListIndex,5]
        '          adel(.Unselected_Obj_Array, .Unselected_Obj.ListIndex)
        '          If alen(.Unselected_Obj_Array, 1) > 1 Then
        '  declare .Unselected_obj_array[alen(.Unselected_Obj_Array,1)-1,5]
        '          Else
        '  .Unselected_obj_array[1,1]=""
        '  .Unselected_obj_array[1,2]=""
        '  .Unselected_obj_array[1,5]=0
        '          End If
        '          .Selected_obj_count = .Selected_obj_count + 1
        '      End If


    End Sub
    Private Sub UnselectObjective()
        With oReportScreen
            If .Selected_Obj.SelectedIndex >= 0 And _
            "" <> SelectedObjArray(.Selected_Obj.SelectedIndex).Title.Trim Then
                Dim pig, cow As Integer
                ReDim Preserve UnSelectedObjArray(UnSelectedObjArray.GetUpperBound(0) + 1)
                UnSelectedObjArray(UnSelectedObjArray.GetUpperBound(0)) = SelectedObjArray(.Selected_Obj.SelectedIndex)
                cow = 0
                Dim tempray(SelectedObjArray.GetUpperBound(0) - 1) As struObj
                For pig = 0 To SelectedObjArray.GetUpperBound(0)
                    If pig = .Selected_Obj.SelectedIndex Then
                    Else
                        tempray(cow) = SelectedObjArray(pig)
                        cow = cow + 1
                    End If
                Next
                ReDim SelectedObjArray(tempray.GetUpperBound(0))
                For cow = 0 To tempray.GetUpperBound(0)
                    SelectedObjArray(cow) = tempray(cow)
                Next
                Dim comp As New ObjTitleComparer
                UnSelectedObjArray.Sort(UnSelectedObjArray, comp)
                .Selected_Obj.Items.Clear()
                For cow = 0 To SelectedObjArray.GetUpperBound(0)
                    .Selected_Obj.Items.Add(SelectedObjArray(cow).Title)
                Next
                .Unselected_Obj.Items.Clear()
                For cow = 0 To UnSelectedObjArray.GetUpperBound(0)
                    .Unselected_Obj.Items.Add(UnSelectedObjArray(cow).Title)
                Next
            End If
        End With 'oReportScreen

        '          nextrow = alen(.unselected_obj_array, 1) + 1
        'declare .unselected_obj_array[nextrow,5]
        '.unselected_obj_array[nextrow,1]=.selected_Obj_Array[.selected_Obj.ListIndex,1]
        '.unselected_obj_array[nextrow,2]=.selected_Obj_Array[.selected_Obj.ListIndex,2]
        '.unselected_obj_array[nextrow,3]=.selected_Obj_Array[.selected_Obj.ListIndex,3]
        '.unselected_obj_array[nextrow,4]=.selected_Obj_Array[.selected_Obj.ListIndex,4]
        '.unselected_obj_array[nextrow,5]=.selected_Obj_Array[.selected_Obj.ListIndex,5]
        '          adel(.selected_Obj_Array, .selected_Obj.ListIndex)
        '          If alen(.selected_Obj_Array, 1) > 1 Then
        '  declare .selected_obj_array[alen(.selected_Obj_Array,1)-1,5]
        '          Else
        '  .selected_obj_array[1,1]=""
        '  .selected_obj_array[1,2]=""
        '  .selected_obj_array[1,5]=0
        '          End If
        '          .Selected_obj_count = .Selected_obj_count - 1
        '      End If

    End Sub

    Friend Sub ActionOn_LuCombo_SelectedIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs)

        Dim cap4 As String

        With oReportScreen
            If .LuCombo.Items(.LuCombo.SelectedIndex).ToLower.Trim = "other client" Or _
               .LuCombo.Items(.LuCombo.SelectedIndex).ToLower.Trim = "one client" Then
                cap4 = "Select "
                .Label4.Text = cap4 + ReferToCli
                .Label4.Visible = True
                .SelCli.Visible = True
                .SelCli.Enabled = True
            ElseIf .LuCombo.Items(.LuCombo.SelectedIndex).ToLower.Trim = "all clients" Then
                .Label4.Visible = False
                .SelCli.Visible = False
                .SelCli.Enabled = False
            End If
        End With 'oReportScreen
        If (SelectorArray(0).byAudit Or SelectorArray(0).byEventLog) And oReportScreen.LuCombo.SelectedIndex >= 0 Then
            oReportScreen.Check1.Checked = True
        End If

    End Sub 'ActionOnLuCombo_SelectedIndexChanged

    Friend Sub ActionOn_NatCombo_SelectedIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs)

        Dim cap4 As String

        With oReportScreen
            If .NatCombo.Items(.NatCombo.SelectedIndex).ToLower.Trim = "other client" Or _
            .NatCombo.Items(.NatCombo.SelectedIndex).ToLower.Trim = "one client" Then
                cap4 = "Select "
                .Label4.Text = cap4 + ReferToCli
                .Label4.Visible = True
                .SelCli.Visible = True
                .SelCli.Enabled = True
            ElseIf .NatCombo.Items(.NatCombo.SelectedIndex).ToLower.Trim = "all clients" Then
                .Label4.Visible = False
                .SelCli.Visible = False
                .SelCli.Enabled = False
            End If
        End With 'oReportScreen

        If (SelectorArray(0).byAudit Or SelectorArray(0).byEventLog) And oReportScreen.NatCombo.SelectedIndex >= 0 Then
            oReportScreen.Check2.Checked = True
        End If

    End Sub 'ActionOnNatCombo_SelectedIndexChanged

    Friend Sub ActionOn_PlCombo_SelectedIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs)

        Dim cap4 As String

        With oReportScreen
            If .PlCombo.Items(.PlCombo.SelectedIndex).ToLower.Trim = "other client" Or _
            .PlCombo.Items(.PlCombo.SelectedIndex).ToLower.Trim = "one client" Then
                cap4 = "Select "
                .Label4.Text = cap4 + ReferToCli
                .Label4.Visible = True
                .SelCli.Visible = True
                .SelCli.Enabled = True
            ElseIf .PlCombo.Items(.PlCombo.SelectedIndex).ToLower.Trim = "all clients" Then
                .Label4.Visible = False
                .SelCli.Visible = False
                .SelCli.Enabled = False
            End If
        End With 'oReportScreen

        If (SelectorArray(0).byAudit Or SelectorArray(0).byEventLog) And oReportScreen.PlCombo.SelectedIndex >= 0 Then
            oReportScreen.Check3.Checked = True
        End If

    End Sub 'ActionOnPlCombo_SelectedIndexChanged

    Friend Sub ActionOn_AggCombo_SelectedIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs)

        Dim cap4 As String

        With oReportScreen
            If .AggCombo.Items(.AggCombo.SelectedIndex).ToLower.Trim = "other client" Or _
            .AggCombo.Items(.AggCombo.SelectedIndex).ToLower.Trim = "one client" Then
                cap4 = "Select "
                .Label4.Text = cap4 + ReferToCli
                .Label4.Visible = True
                .SelCli.Visible = True
                .SelCli.Enabled = True
            ElseIf .AggCombo.Items(.AggCombo.SelectedIndex).ToLower.Trim = "all clients" Then
                .Label4.Visible = False
                .SelCli.Visible = False
                .SelCli.Enabled = False
            End If
        End With 'oReportScreen

    End Sub 'ActionOnAggCombo_SelectedIndexChanged

    Friend Sub ActionOn_ITCombo_SelectedIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs)

        Dim cap4 As String

        With oReportScreen
            If .ITCombo.Items(.ITCombo.SelectedIndex).ToLower.Trim = "other client" Or _
            .ITCombo.Items(.ITCombo.SelectedIndex).ToLower.Trim = "one client" Then
                cap4 = "Select "
                .Label4.Text = cap4 + ReferToCli
                .Label4.Visible = True
                .SelCli.Visible = True
                .SelCli.Enabled = True
            ElseIf .ITCombo.Items(.ITCombo.SelectedIndex).ToLower.Trim = "all clients" Then
                .Label4.Visible = False
                .SelCli.Visible = False
                .SelCli.Enabled = False
            End If
        End With 'oReportScreen

    End Sub 'ActionOnITCombo_SelectedIndexChanged

    Friend Sub ActionOn_SevCombo_SelectedIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs)

        Dim cap4 As String

        With oReportScreen
            If .SevCombo.Items(.SevCombo.SelectedIndex).ToLower.Trim = "other client" _
            Or .SevCombo.Items(.SevCombo.SelectedIndex).ToLower.Trim = "one client" Then
                cap4 = "Select "
                .Label4.Text = cap4 + ReferToCli
                .Label4.Visible = True
                .SelCli.Visible = True
                .SelCli.Enabled = True
            ElseIf .SevCombo.Items(.SevCombo.SelectedIndex).ToLower.Trim = "all clients" Then
                .Label4.Visible = False
                .SelCli.Visible = False
                .SelCli.Enabled = False
            End If
        End With 'oReportScreen

    End Sub 'ActionOnSevCombo_SelectedIndexChanged

End Class
Class ObjTitleComparer
    Implements IComparer 'Implement the IComparer Interface 
    Overloads Function Compare(ByVal x As Object, ByVal y As Object) As Integer Implements IComparer.Compare
        'If CType(x, struObj).Title > CType(y, struObj).Title Then
        '    Return 1
        'ElseIf CType(x, struObj).Title = CType(y, struObj).Title Then
        '    Return 0
        'Else
        '    Return -1
        'End If
        Return StrComp((DirectCast(x, cusBehaviorReportScreen.struObj).Title), (DirectCast(y, cusBehaviorReportScreen.struObj).Title), CompareMethod.Binary)
        'Return CType(x, struObj).Title - CType(y, struObj).Title
        'If x.id is bigger than y.id then x.id-y.id will be positive. 
        'And if y.id is bigger, then x.id-y.id will be negative
        'And finally if they are equal then x.id-y.id will equal zero.
    End Function
End Class
