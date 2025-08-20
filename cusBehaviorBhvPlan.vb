Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection
Public Class cusBehaviorBhvPlan

    Friend WithEvents oMainForm As PPSDotNet.Form1
    Private oBhvPlan As cntBhvPlan

    'Data Adapters
    Friend daBhvPlan As New OdbcDataAdapter
    Friend daBtarget As New OdbcDataAdapter
    Friend daHypo As New OdbcDataAdapter
    Friend daReplace As New OdbcDataAdapter
    Friend daPrevent As New OdbcDataAdapter
    Friend daResponse As New OdbcDataAdapter
    Friend daABCfactors As New OdbcDataAdapter
    Friend daOtherComp As New OdbcDataAdapter

    'Data Sets
    Friend dsBhvPlan As New DataSet
    Friend dsBtarget As New DataSet
    Friend dsHypo As New DataSet
    Friend dsReplace As New DataSet
    Friend dsPrevent As New DataSet
    Friend dsResponse As New DataSet
    Friend dsABCfactors As New DataSet
    Friend dsOtherComp As New DataSet

    'Connections
    Private BhvPlanConnection As New OdbcConnection(strconn)
    Private BtargetConnection As New OdbcConnection(strconn)
    Private HypoConnection As New OdbcConnection(strconn)
    Private ReplaceConnection As New OdbcConnection(strconn)
    Private PreventConnection As New OdbcConnection(strconn)
    Private ResponseConnection As New OdbcConnection(strconn)
    Private ABCfactorsConnection As New OdbcConnection(strconn)
    Private OtherCompConnection As New OdbcConnection(strconn)

    'ODBC Commands
    Private BhvPlanInsertCmd As OdbcCommand
    Private BhvPlanUpdateCommand As OdbcCommand
    Private BhvPlanDeleteCommand As OdbcCommand
    Private BtargetInsertCommand As OdbcCommand
    Private BtargetUpdateCommand As OdbcCommand
    Private BtargetDeleteCommand As OdbcCommand
    Private BhvPlanCmd As OdbcCommand
    Private BtargetCmd As OdbcCommand
    Private HypoCmd As OdbcCommand
    Private ReplaceCmd As OdbcCommand
    Private PreventCmd As OdbcCommand
    Private ResponseCmd As OdbcCommand
    Private ABCfactorsCmd As OdbcCommand
    Private OtherCompCmd As OdbcCommand

    'ODBC Transactions
    Private BhvPlanTrans As OdbcTransaction
    Private BtargetTrans As OdbcTransaction
    Private HypoTrans As OdbcTransaction
    Private ReplaceTrans As OdbcTransaction
    Private PreventTrans As OdbcTransaction
    Private ResponseTrans As OdbcTransaction
    Private ABCfactorsTrans As OdbcTransaction
    Private OtherCompTrans As OdbcTransaction

    'Transaction Flags
    Private BtargetTransCommitted As Boolean
    Private BhvPlanTransCommitted As Boolean
    Private HypoTransCommitted As Boolean
    Private ReplaceTransCommitted As Boolean
    Private PreventTransCommitted As Boolean
    Private ResponseTransCommitted As Boolean
    Private ABCfactorsTransCommitted As Boolean
    Private OtherCompTransCommitted As Boolean


    Friend Structure struBWatchLib
        Friend factrTitle As String
        Friend abcFactors As String
        Friend FactrCount As Integer
    End Structure
    Friend Structure struBPreventLib
        Friend IntervName As String
        Friend When_Done As String
        Friend Notes As String
    End Structure
    Friend Structure struBReplaceLib
        Friend Type As String
        Friend Notes As String
    End Structure
    Friend Structure struBResponseLib
        Friend IntervName As String
        Friend Notes As String
        Friend Restrictiv As Boolean
    End Structure

    Friend formcap As String


    Friend inedit As Boolean
    Friend PerSes(1) As String
    Friend ReplaceList(0) As struBReplaceLib
    Friend FactorList(0) As struBWatchLib
    Friend PreventList(0) As struBPreventLib
    Friend ResponseList(0) As struBResponseLib

    Friend InsertingNow, g1HasInsert, g1HasEdit, InLoad, InEditOrInsert As Boolean
    Friend CanInsertPlans, CanEditPlans, CanDeletePlans As Boolean
    Friend CanInsertTargets, CanEditTargets, CanDeleteTargets As Boolean
    Friend CanInsertHypos, CanEditHypos, CanDeleteHypos As Boolean
    Friend CanInsertReplacements, CanEditReplacements, CanDeleteReplacements As Boolean
    Friend CanInsertPreventives, CanEditPreventives, CanDeletePreventives As Boolean
    Friend CanInsertResponses, CanEditResponses, CanDeleteResponses As Boolean
    Friend CanInsertABCs, CanEditABCs, CanDeleteABCs As Boolean
    Friend CanInsertOtherComps, CanEditOtherComps, CanDeleteOtherComps As Boolean

    Private nCurrentCli As Integer = -9

    Friend Sub ActionOnBhvPlan_Load(ByRef oCtrl As cntBhvPlan, ByRef oForm As PPSDotNet.Form1)

        oBhvPlan = oCtrl
        oMainForm = oForm

        If openclikey <> nCurrentCli Then
            If nCurrentCli = -9 Then
                ' Bind the various container controls 
                ' to procedures of this class
                '------------------------------------
                PerformLogicBindings()

                SetRights()
                GetListItems()
                LoadPlanData()
                LoadTargetData()
                LoadHypoData()
                LoadReplacementData()
                LoadPreventData()
                LoadResponseData()
                LoadABCfactorsData()
                LoadOtherCompData()

                FormatControl()

            Else
                SetRights()
                GetListItems()
                LoadPlanData()
                LoadTargetData()
                LoadHypoData()
                LoadReplacementData()
                LoadPreventData()
                LoadResponseData()
                LoadABCfactorsData()
                LoadOtherCompData()
            End If
        Else
            StartBhvPlanTransaction()
            StartTargetTransaction()
            StartHypoTransaction()
            StartReplaceTransaction()
            StartPreventTransaction()
            StartResponseTransaction()
            StartABCfactorsTransaction()
            StartOtherCompTransaction()
        End If


    End Sub 'ActionOnBhvPlan_Load
    Private Sub FormatControl()

        BtargetTransCommitted = True
        BhvPlanTransCommitted = True
        HypoTransCommitted = True
        ReplaceTransCommitted = True
        PreventTransCommitted = True
        ResponseTransCommitted = True
        ABCfactorsTransCommitted = True
        OtherCompTransCommitted = True

        With oBhvPlan
            .Visible = False

            InLoad = True
            InEditOrInsert = False
            If past Then
                formcap = "Personal Planning System - Past Behavior Plans for " + openfirst.Trim + " " + openlast.Trim
                'this.archiveflagfieldname = "is_current"
                g1HasInsert = False 'this.hasinsert=false
                g1HasEdit = False 'this.hasedit=false
            Else
                formcap = "Personal Planning System - Behavior Plans for " + openfirst.Trim + " " + openlast.Trim
                'this.archiveflagfieldname = "is_current"
            End If
            .Text = formcap

            .Check1.Text = .Check1.Text.Replace("<person>", openfirst.Trim)


            'holdhelp = helpvect

            PerSes(0) = "Periods"
            PerSes(1) = "Sessions"
            ResponseList(0).IntervName = ""
            ResponseList(0).Notes = ""
            ResponseList(0).Restrictiv = False
            ReplaceList(0).Notes = ""
            ReplaceList(0).Type = ""
            PreventList(0).IntervName = ""
            PreventList(0).Notes = ""
            PreventList(0).When_Done = ""
            FactorList(0).factrTitle = ""
            FactorList(0).abcFactors = ""
            FactorList(0).FactrCount = 0

            '.showtips=true
            'If permitted("STAFF", "SELECT") Then
            '    oStaff = CreateObject("ADODB.Recordset")
            '    oStaff.activeconnection = oConnection
            '    oStaff.Open("select tooltips from staff where staff_key=" + LTrim(Str(userstafky)))
            '    If .not.oStaff.eof Then
            '        .showtips = oStaff.fields("tooltips").value
            '        oStaff.Close()
            '    End If
            '    oStaff = ""
            '    release(oStaff)
            'End If


            ' Set up DataGrid1
            .Gsel1.DataGrid.DataSource = dsBhvPlan
            .Gsel1.DataGrid.DataMember = "BhvPlan"

            FormatGsel("BhvPlan", .GSel1)

            Dim ts1 As New DataGridTableStyle
            ts1.MappingName = "BhvPlan"
            ' 0. objno, 
            ' 1. title, 
            ' 2. behavexist, 
            ' 3. bprecursor, 
            ' 4. bfreefactr, 
            ' 5. bgenhypoth, 
            ' 6. lesrestric, 
            ' 7. reinfoplan, 
            ' 8. staff_key, 
            ' 9. effective, 
            '10. is_current, 
            '11. status, 
            '12. bhvpln_key 
            With ts1.GridColumnStyles
                'ts1.GridColumnStyles.Add(New DataGridTimePickerColumn)
                ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(0)
                    .HeaderText = "Objective Nunber"
                    .MappingName = "objno"
                    .Width = 0.2 * oBhvPlan.Gsel1.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(1)
                    .HeaderText = "Title"
                    .MappingName = "title"
                    .Width = 0.83 * oBhvPlan.Gsel1.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
                oBhvPlan.Gsel1.DataGrid.TableStyles.Add(ts1)
            End With
            .Gsel1.DataGrid.CaptionVisible = False
            '.Gsel1.gInsert.Enabled = g1HasInsert AndAlso permitted("bhvPlans", "Insert")
            '.Gsel1.gEdit.Enabled = g1HasEdit AndAlso permitted("bhvPlans", "Update")
            '.Gsel1.gDelete.Enabled = permitted("bhvPlans", "Delete")
            .Gsel1.gInsert.Enabled = CanInsertPlans
            .Gsel1.gEdit.Enabled = dsBhvPlan.Tables(0).Rows.Count > 0 AndAlso CanEditPlans
            .Gsel1.gDelete.Enabled = dsBhvPlan.Tables(0).Rows.Count > 0 AndAlso CanDeletePlans
            .Gsel1.gInsert.Visible = True
            .Gsel1.gEdit.Visible = True
            .Gsel1.gDelete.Visible = True
            .Gsel1.gOK.Visible = False
            .Gsel1.gCancel.Visible = False
            BhvPlan_Enabler(False)
            ' 0. objno, 
            ' 1. title, 
            .Check1.DataBindings.Add("Checked", dsBhvPlan, "bhvplan.behavexist") ' 2. behavexist, 
            'If dsBhvPlan.Tables(0).Rows(0)(2) Then
            '    .Check1.CheckState = CheckState.Checked
            'Else
            '    .Check1.CheckState = CheckState.Unchecked
            'End If
            .hdsEditBox1.DataBindings.Add("Text", dsBhvPlan, "bhvplan.bprecursor") ' 3. bprecursor, 
            .hdsEditBox2.DataBindings.Add("Text", dsBhvPlan, "bhvplan.bfreefactr") ' 4. bfreefactr, 
            .hdsEditBox3.DataBindings.Add("Text", dsBhvPlan, "bhvplan.bgenhypoth") ' 5. bgenhypoth, 
            .TextBox10.DataBindings.Add("Text", dsBhvPlan, "bhvplan.lesrestric") ' 6. lesrestric, 
            .TextBox11.DataBindings.Add("Text", dsBhvPlan, "bhvplan.reinfoplan") ' 7. reinfoplan, 
            ' 8. staff_key, 
            .ComboBox1.Items.Clear()
            Dim rat As Integer
            For rat = 0 To allStaff.GetUpperBound(0)
                .ComboBox1.Items.Add(allStaff(rat).StaffName)
            Next
            .DateTimePicker1.DataBindings.Add("Value", dsBhvPlan, "bhvplan.effective") ' 9. effective, 
            '10. is_current, 
            '.Combo2.DataBindings.Add("Text", dsBhvPlan, "bhvplan.status") '11. status, 
            .ComboBox2.Items.Add("Proposed")
            .ComboBox2.Items.Add("Approved")
            .ComboBox2.Items.Add("Approved (start later)")
            .ComboBox2.Items.Add("Disapproved")
            .ComboBox2.Items.Add("Discontinued")
            '12. bhvpln_key 


            'parameters(insertnow, gotokey, gselref, datarayrow, dataraycol)
            .btnSpellChkr.Enabled = False
            'If pcount() < 2 Then
            '    gotokey = 0
            'End If
            InsertingNow = InsertNow
            'If Type("goalform") = "O" Then
            '    goalform.alwaysontop = False
            '    oBhvPlan.alwaysontop = True
            'End If
            'If Type("assessorform") = "O" Then
            '    assessorform.alwaysontop = False
            '    oBhvPlan.alwaysontop = True
            'End If

            'Set up DataGrid2
            .Gsel2.DataGrid.DataSource = dsBtarget
            .Gsel2.DataGrid.DataMember = "BTargets"

            FormatGsel("BTargets", .GSel2)

            Dim DateCol1 As New DataGridDatePickerColumn
            Dim DateCol2 As New DataGridDatePickerColumn
            Dim ts2 As New DataGridTableStyle
            ts2.MappingName = "BTargets"
            ' 0. type, 
            ' 1. objno, 
            ' 2. hyponumber, 
            ' 3. countt, 
            ' 4. targtmunit, 
            ' 5. startdate, 
            ' 6. DateTime, 
            ' 7. sampling, 
            ' 8. hypothes_key, 
            ' 9. notes, 
            '10. datacollec, 
            '11. criterimon, 
            '12. criterilas, 
            '13. criteriper, 
            '14. btarget_key 
            With ts2.GridColumnStyles
                ts2.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(0)
                    .HeaderText = "Targeted Behavior"
                    .MappingName = "type"
                    .Width = 0.28 * oBhvPlan.Gsel2.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts2.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(1)
                    .HeaderText = "Target #"
                    .MappingName = "objno"
                    .Width = 0.1 * oBhvPlan.Gsel2.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts2.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(2)
                    .HeaderText = "Hyp #"
                    .MappingName = "hyponumber"
                    .Width = 0.1 * oBhvPlan.Gsel2.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts2.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(3)
                    .HeaderText = "Target Rate"
                    .MappingName = "countt"
                    .Width = 0.1 * oBhvPlan.Gsel2.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts2.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(4)
                    .HeaderText = "Per Period"
                    .MappingName = "targtmunit"
                    .Width = 0.1 * oBhvPlan.Gsel2.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts2.GridColumnStyles.Add(DateCol1)
                With .Item(5)
                    .HeaderText = "Start Date"
                    .MappingName = "startdate"
                    .Width = 0.15 * oBhvPlan.Gsel2.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts2.GridColumnStyles.Add(DateCol2)
                With .Item(6)
                    .HeaderText = "Target Date"
                    .MappingName = "DateTime"
                    .Width = 0.15 * oBhvPlan.Gsel2.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts2.GridColumnStyles.Add(New DataGridTextBoxColumn)
                oBhvPlan.Gsel2.DataGrid.TableStyles.Add(ts2)
            End With
            'ts2.GridColumnStyles.Add(New DataGridDatePickerColumn)
            'ts2.GridColumnStyles.Add(New DataGridDatePickerColumn)
            .Gsel2.DataGrid.CaptionVisible = False
            '.Gsel2.gInsert.Enabled = g1HasInsert AndAlso permitted("btargets", "Insert")
            '.Gsel2.gEdit.Enabled = g1HasEdit AndAlso permitted("btargets", "Update")
            '.Gsel2.gDelete.Enabled = permitted("btargets", "Delete")
            .Gsel2.gInsert.Enabled = CanInsertTargets
            .Gsel2.gEdit.Enabled = dsBtarget.Tables(0).Rows.Count > 0 AndAlso CanEditTargets
            .Gsel2.gDelete.Enabled = dsBtarget.Tables(0).Rows.Count > 0 AndAlso CanDeleteTargets
            .Gsel2.gInsert.Visible = False
            .Gsel2.gEdit.Visible = False
            .Gsel2.gDelete.Visible = False
            .Gsel2.gOK.Visible = False
            .Gsel2.gCancel.Visible = False
            BTarget_Enabler(False)
            ' 0. type, 
            ' 1. objno, 
            ' 2. hyponumber, 
            ' 3. countt, 
            ' 4. targtmunit, 
            ' 5. startdate, 
            ' 6. DateTime, 
            ' 7. sampling, 
            ' 8. hypothes_key, 
            .TextBox1.DataBindings.Add("Text", dsBtarget, "btargets.notes") ' 9. notes, 
            '10. datacollec, 
            .NumericUpDown1.DataBindings.Add("Value", dsBtarget, "btargets.criterimon") '11. criterimon, 
            .NumericUpDown2.DataBindings.Add("Value", dsBtarget, "btargets.criterilas") '12. criterilas, 
            '13. criteriper, 
            '14. btarget_key 


            'Set up DataGrid3
            .Gsel3.DataGrid.DataSource = dsHypo
            .Gsel3.DataGrid.DataMember = "Hypos"

            FormatGsel("Hypos", .GSel3)

            Dim ts3 As New DataGridTableStyle
            ts3.MappingName = "Hypos"

            '0. hyponumber, 
            '1. antecedent, 
            '2. targbehav, 
            '3. bhvpurpose, 
            '4. hypothes_key 

            With ts3.GridColumnStyles
                'ts3.GridColumnStyles.Add(New DataGridTimePickerColumn)
                ts3.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(0)
                    .HeaderText = "Hyp #"
                    .MappingName = "hyponumber"
                    .Width = 0.07 * oBhvPlan.Gsel3.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts3.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(1)
                    .HeaderText = "When this happens"
                    .MappingName = "antecedent"
                    .Width = 0.3 * oBhvPlan.Gsel3.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts3.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(2)
                    .HeaderText = openfirst.Trim + " may engage in"
                    .MappingName = "targbehav"
                    .Width = 0.3 * oBhvPlan.Gsel3.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts3.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(3)
                    .HeaderText = "To bring about this"
                    .MappingName = "bhvpurpose"
                    .Width = 0.3 * oBhvPlan.Gsel3.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts3.GridColumnStyles.Add(New DataGridTextBoxColumn)
                oBhvPlan.Gsel3.DataGrid.TableStyles.Add(ts3)
            End With
            .Gsel3.DataGrid.CaptionVisible = True
            .Gsel3.DataGrid.CaptionText = "Specific Hypotheses"
            .Gsel3.DataGrid.CaptionForeColor = Color.Black
            '.Gsel3.gInsert.Enabled = g1HasInsert AndAlso permitted("hypothes", "Insert")
            '.Gsel3.gEdit.Enabled = g1HasEdit AndAlso permitted("hypothes", "Update")
            '.Gsel3.gDelete.Enabled = permitted("hypothes", "Delete")
            .Gsel3.gInsert.Enabled = CanInsertHypos
            .Gsel3.gEdit.Enabled = dsHypo.Tables(0).Rows.Count > 0 AndAlso CanEditHypos
            .Gsel3.gDelete.Enabled = dsHypo.Tables(0).Rows.Count > 0 AndAlso CanDeleteHypos
            .Gsel3.gInsert.Visible = True
            .Gsel3.gEdit.Visible = True
            .Gsel3.gDelete.Visible = True
            .Gsel3.gOK.Visible = False
            .Gsel3.gCancel.Visible = False
            hypo_Enabler(False)
            'Set up datagrid4
            .Gsel4.DataGrid.CaptionVisible = True
            .Gsel4.DataGrid.CaptionText = "Encourage these behaviors to replace "
            .Gsel4.DataGrid.CaptionForeColor = Color.Black

            .Gsel4.DataGrid.DataSource = dsReplace
            .GSel4.DataGrid.DataMember = "Replace"

            FormatGsel("Replace", .GSel4)

            Dim ts4 As New DataGridTableStyle
            ts4.MappingName = "Replace"

            '0. type, 
            '1. notes, 
            '2. breplpln_key 

            With ts4.GridColumnStyles
                'ts4.GridColumnStyles.Add(New DataGridTimePickerColumn)
                ts4.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(0)
                    '.HeaderText = "Hyp #"
                    .MappingName = "type"
                    .Width = 0.97 * oBhvPlan.Gsel4.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts4.GridColumnStyles.Add(New DataGridTextBoxColumn)
                oBhvPlan.Gsel4.DataGrid.TableStyles.Add(ts4)
            End With
            '.Gsel4.gInsert.Enabled = g1HasInsert AndAlso permitted("breplaceplan", "Insert")
            '.Gsel4.gEdit.Enabled = g1HasEdit AndAlso permitted("breplaceplan", "Update")
            '.Gsel4.gDelete.Enabled = permitted("breplaceplan", "Delete")
            .Gsel4.gInsert.Enabled = CanInsertReplacements
            .Gsel4.gEdit.Enabled = dsReplace.Tables(0).Rows.Count > 0 AndAlso CanEditReplacements
            .Gsel4.gDelete.Enabled = dsReplace.Tables(0).Rows.Count > 0 AndAlso CanDeleteReplacements
            .Gsel4.gInsert.Visible = True
            .Gsel4.gEdit.Visible = True
            .Gsel4.gDelete.Visible = True
            .Gsel4.gOK.Visible = False
            .Gsel4.gCancel.Visible = False
            Replace_Enabler(False)

            .TextBox2.DataBindings.Add("Text", dsReplace, "Replace.notes")

            'Set up datagrid5
            .Gsel5.DataGrid.DataSource = dsPrevent
            .Gsel5.DataGrid.DataMember = "Prevent"

            FormatGsel("Prevent", .GSel5)

            Dim ts5 As New DataGridTableStyle
            ts5.MappingName = "Prevent"

            '0. intervname, 
            '1. when_done, 
            '2. notes, 
            '3. bprevpln_key

            With ts5.GridColumnStyles
                'ts5.GridColumnStyles.Add(New DataGridTimePickerColumn)
                ts5.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(0)
                    .HeaderText = "Preventive measures"
                    .MappingName = "intervname"
                    .Width = 0.45 * oBhvPlan.Gsel5.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts5.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(1)
                    .HeaderText = "When done"
                    .MappingName = "when_done"
                    .Width = 0.45 * oBhvPlan.Gsel5.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts5.GridColumnStyles.Add(New DataGridTextBoxColumn)
                oBhvPlan.Gsel5.DataGrid.TableStyles.Add(ts5)
            End With
            .Gsel5.DataGrid.CaptionVisible = False
            '.Gsel5.gInsert.Enabled = g1HasInsert AndAlso permitted("bPreventplan", "Insert")
            '.Gsel5.gEdit.Enabled = g1HasEdit AndAlso permitted("bPreventplan", "Update")
            '.Gsel5.gDelete.Enabled = permitted("bPreventplan", "Delete")
            .Gsel5.gInsert.Enabled = CanInsertPreventives
            .Gsel5.gEdit.Enabled = dsPrevent.Tables(0).Rows.Count > 0 AndAlso CanEditPreventives
            .Gsel5.gDelete.Enabled = dsPrevent.Tables(0).Rows.Count > 0 AndAlso CanDeletePreventives
            .Gsel5.gInsert.Visible = True
            .Gsel5.gEdit.Visible = True
            .Gsel5.gDelete.Visible = True
            .Gsel5.gOK.Visible = False
            .Gsel5.gCancel.Visible = False
            Prevent_Enabler(False)

            .TextBox5.DataBindings.Add("Text", dsPrevent, "Prevent.notes")

            'Set up datagrid6
            .Gsel6.DataGrid.CaptionVisible = True
            .Gsel6.DataGrid.CaptionText = "Respond to <BTarget> with these interventions"
            .Gsel6.DataGrid.CaptionForeColor = Color.Black

            .Gsel6.DataGrid.DataSource = dsResponse
            .GSel6.DataGrid.DataMember = "Response"

            FormatGsel("Response", .GSel6)

            Dim ts6 As New DataGridTableStyle
            ts6.MappingName = "Response"

            '0. intervname, 
            '1. notes, 
            '2. restrictiv, 
            '3. bresppln_key 

            With ts6.GridColumnStyles
                'ts6.GridColumnStyles.Add(New DataGridTimePickerColumn)
                ts6.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(0)
                    '.HeaderText = "Responseive measures"
                    .MappingName = "intervname"
                    .Width = 0.45 * oBhvPlan.Gsel6.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts6.GridColumnStyles.Add(New DataGridTextBoxColumn)
                oBhvPlan.Gsel6.DataGrid.TableStyles.Add(ts6)
            End With
            '.Gsel6.ginsert.Enabled = g1HasInsert AndAlso permitted("bresponseplan", "Insert")
            '.Gsel6.gEdit.Enabled = g1HasEdit AndAlso permitted("bresponseplan", "Update")
            '.Gsel6.gDelete.Enabled = permitted("bresponseplan", "Delete")
            .Gsel6.ginsert.Enabled = CanInsertResponses
            .Gsel6.gEdit.Enabled = dsResponse.Tables(0).Rows.Count > 0 AndAlso CanEditResponses
            .Gsel6.gDelete.Enabled = dsResponse.Tables(0).Rows.Count > 0 AndAlso CanEditResponses
            .Gsel6.ginsert.Visible = True
            .Gsel6.gEdit.Visible = True
            .Gsel6.gDelete.Visible = True
            .Gsel6.gOK.Visible = False
            .Gsel6.gCancel.Visible = False
            Response_Enabler(False)

            '0. intervname, 
            .TextBox6.DataBindings.Add("Text", dsResponse, "Response.notes") '1. notes, 
            .CheckBox2.DataBindings.Add("Checked", dsResponse, "Response.restrictiv") '2. restrictiv, 
            '3. bresppln_key 

            'Set up datagrid7
            .Gsel7.DataGrid.DataSource = dsABCfactors
            .Gsel7.DataGrid.DataMember = "ABCfactors"

            FormatGsel("ABCfactors", .GSel7)

            Dim ts7 As New DataGridTableStyle
            ts7.MappingName = "ABCfactors"

            '0. factorname, 
            '1. abcfactors, 
            '2. factrcount, 
            '3. bwatch_key 
            'bwatch

            With ts7.GridColumnStyles
                'ts7.GridColumnStyles.Add(New DataGridTimePickerColumn)
                ts7.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(0)
                    .HeaderText = "Report the presence of these ABC Factor sets"
                    .MappingName = "factorname"
                    .Width = 0.97 * oBhvPlan.Gsel7.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts7.GridColumnStyles.Add(New DataGridTextBoxColumn)
                oBhvPlan.Gsel7.DataGrid.TableStyles.Add(ts7)
            End With
            .Gsel7.DataGrid.CaptionVisible = False
            '.Gsel7.gInsert.Enabled = g1HasInsert AndAlso permitted("bwatch", "Insert")
            '.Gsel7.gEdit.Enabled = g1HasEdit AndAlso permitted("bwatch", "Update")
            '.Gsel7.gDelete.Enabled = permitted("bwatch", "Delete")
            .Gsel7.gInsert.Enabled = CanInsertABCs
            .Gsel7.gEdit.Enabled = dsABCfactors.Tables(0).Rows.Count > 0 AndAlso CanEditABCs
            .Gsel7.gDelete.Enabled = dsABCfactors.Tables(0).Rows.Count > 0 AndAlso CanDeleteABCs
            .Gsel7.gInsert.Visible = True
            .Gsel7.gEdit.Visible = True
            .Gsel7.gDelete.Visible = True
            .Gsel7.gOK.Visible = False
            .Gsel7.gCancel.Visible = False
            ABCfactors_Enabler(False)

            '0. factorname, 
            .TextBox7.DataBindings.Add("Text", dsABCfactors, "ABCfactors.abcfactors") '1. abcfactors, 
            '2. factrcount, 
            '3. bwatch_key 



            'choices for type
            '	declare this.choices[8]
            '	this.choices[1]=refertotrain
            '	this.choices[2]=refertoserv
            '	this.choices[3]="Assistive Device"
            '	this.choices[4]="Behavior Plan"
            '	this.choices[5]="Approach/Strategy"
            '	this.choices[6]="Risk Factor"
            '	this.choices[7]="Alert"
            '	this.choices[8]=""
            '	this.rowsource="this.choices"

            'Set up datagrid8
            .Gsel8.DataGrid.DataSource = dsOtherComp
            .GSel8.DataGrid.DataMember = "OtherComp"

            FormatGsel("OtherComp", .GSel8)

            '  0. recommendations.title, 
            '  1. status, 
            '  2. rtype, 
            '  3. number, 
            '  4. rtrim(staff.ffirst)+' '+staff.llast as staffull
            '  5. recommendations.discipline, 
            '  6. recommendations.asection_key
            '  7. '' as assessments.title, 
            '  8. '' as assessment_section_done.sectioname,
            '  9. recommendations.staff_key
            ' 10. recommendations.tobj_key
            ' 11. recommendations.sobj_key
            ' 12. recommendations.assisdev_key
            ' 13. recommendations.goal_key
            ' 14. recommendations.accepted
            ' 15. recommendations.declined
            ' 16. recommendations.recommendation
            ' 17. recommendations.rationale
            ' 18. recommendations.recomend_key

            Dim ts8 As New DataGridTableStyle
            ts8.MappingName = "OtherComp"

            With ts8.GridColumnStyles
                'ts8.GridColumnStyles.Add(New DataGridTimePickerColumn)
                ts8.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(0)
                    .HeaderText = "Approaches and Strategies for this Behavior Plan"
                    .MappingName = "title"
                    .Width = 0.45 * oBhvPlan.Gsel8.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts8.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(1)
                    .HeaderText = "Status"
                    .MappingName = "status"
                    .Width = 0.2 * oBhvPlan.Gsel8.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts8.GridColumnStyles.Add(New DataGridComboBoxColumn)
                With .Item(2)
                    .HeaderText = "Type"
                    .MappingName = "rtype"
                    .Width = 0.97 * oBhvPlan.Gsel8.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts8.GridColumnStyles.Add(New DataGridTextBoxColumn)
                oBhvPlan.Gsel8.DataGrid.TableStyles.Add(ts8)
            End With
            .Gsel8.DataGrid.CaptionVisible = False
            '.Gsel8.gInsert.Enabled = g1HasInsert AndAlso permitted("recommendations", "Insert")
            '.Gsel8.gEdit.Enabled = g1HasEdit AndAlso permitted("recommendations", "Update")
            '.Gsel8.gDelete.Enabled = permitted("recommendations", "Delete")
            .Gsel8.gInsert.Enabled = CanInsertOtherComps
            .Gsel8.gEdit.Enabled = dsOtherComp.Tables(0).Rows.Count > 0 AndAlso CanEditOtherComps
            .Gsel8.gDelete.Enabled = dsOtherComp.Tables(0).Rows.Count > 0 AndAlso CanDeleteOtherComps
            .Gsel8.gInsert.Visible = True
            .Gsel8.gEdit.Visible = True
            .Gsel8.gDelete.Visible = True
            .Gsel8.gOK.Visible = False
            .Gsel8.gCancel.Visible = False
            OtherComp_Enabler(False)


            '  0. recommendations.title, 
            '  1. status, 
            '  2. rtype, 
            '  3. number, 
            '  4. rtrim(staff.ffirst)+' '+staff.llast as staffull
            '  5. recommendations.discipline, 
            '  6. recommendations.asection_key
            '  7. '' as assessments.title, 
            '  8. '' as assessment_section_done.sectioname,
            '  9. recommendations.staff_key
            ' 10. recommendations.tobj_key
            ' 11. recommendations.sobj_key
            ' 12. recommendations.assisdev_key
            ' 13. recommendations.goal_key
            ' 14. recommendations.accepted
            ' 15. recommendations.declined
            .TextBox8.DataBindings.Add("Text", dsOtherComp, "OtherComp.recommendation") ' 16. recommendations.recommendation
            .TextBox9.DataBindings.Add("Text", dsOtherComp, "OtherComp.rationale") ' 17. recommendations.rationale
            ' 18. recommendations.recomend_key







            '        If del Then
            '            .gsel1.hasinsert = False
            '            .gsel1.hasedit = False
            '        End If
            '        .pageframe1.page2.Label5.Caption = openfirst + " may engage in"
            '        .pageframe1.page1.Check1.Caption = "Does " + openfirst + " engage in a behavior pattern that endangers self, others, property, or " + mkplural(refertogoal) + "?"
            '        .pageframe1.page2.refresh()
            '        dodefault()
            '        .OriginalTop1 = .gsel2.Top
            '        .OriginalTop2 = .Label3.Top
            '        .pageframe1.page2.Combo2.controlsource = ".gsel2.dataray[max(1,.gsel2.list.listindex),11]"
            '        .pageframe1.page3.Text1.controlsource = ".pageframe1.page3.gsel3.dataray[max(1,.pageframe1.page3.gsel3.list.listindex),2]"
            '        .pageframe1.page4.Text1.controlsource = ".pageframe1.page4.gsel5.dataray[max(1,.pageframe1.page4.gsel5.list.listindex),3]"
            '        .pageframe1.page5.Text1.controlsource = ".pageframe1.page5.gsel4.dataray[max(1,.pageframe1.page5.gsel4.list.listindex),2]"
            '        .pageframe1.page5.Check1.controlsource = ".pageframe1.page5.gsel4.dataray[max(1,.pageframe1.page5.gsel4.list.listindex),3]"
            '        .pageframe1.page6.Text1.controlsource = ".pageframe1.page6.gsel2.dataray[max(1,.pageframe1.page6.gsel2.list.listindex),2]"
            '        .pageframe1.page7.Edit1.controlsource = ".pageframe1.page7.gsel1.dataray[max(1,.pageframe1.page7.gsel1.list.listindex),17]"
            '        .pageframe1.page7.Edit2.controlsource = ".pageframe1.page7.gsel1.dataray[max(1,.pageframe1.page7.gsel1.list.listindex),18]"
            '        If glCustom_calif Then
            '  declare .datacollec_choices[5]
            '  .datacollec_choices[1]="Record each instance of the behavior"
            '  .datacollec_choices[2]="Record # of instances and duration of observation"
            '  .datacollec_choices[3]="Record # of instances and severity"
            '  .datacollec_choices[4]="Record # of instances and interference code"
            '  .datacollec_choices[5]="Record # of instances, severity & interference code"
            '            .pageframe1.page2.Combo2.rowsource = ".datacollec_choices"
            '            .pageframe1.page2.Combo2.rowsourcetype = 5
            '        End If
            '        If fromrec Then
            '            recform.alwaysontop = False
            '            oBhvPlan.alwaysontop = True
            '  whichone=recform.gsel1.dataray[max(1,recform.gsel1.list.listindex),19]
            '            whichelem = ascan(.gsel1.dataray, whichone, 1, -1, 11, 8)
            '            .gsel1.list.listindex = whichelem
            '            If whichelem = 0 Then
            '    *.gsel1.binsert.click
            '    *.gsel1.textbox2.value=recform.gsel1.textbox1.value
            '            End If
            '        End If
            'declare .gsel2.dontpostcol[11]
            '.gsel2.dontpostcol[3]=true
            '        If insertnow Then
            '            .gsel1.binsert.click()
            '            If fromrec Then
            '                .gsel1.textbox2.value = recform.gsel1.textbox1.value
            '            End If
            '            .recommend_linked_from = True
            '            .recommend_gsel_ref = gselref
            '            .recommend_dataray_col = dataraycol
            '            .recommend_dataray_row = datarayrow
            '        Else
            '            If gotokey > 0 Then
            '                .gsel1.list.ListIndex = ascan(.gsel1.dataray, gotokey, 1, -1, alen(.gsel1.dataray, 2), 8)
            '            End If
            '            .loadbhvplan()
            '        End If
            '        .activetab = 1
            .Gsel2.DataGrid.Visible = False
            .Gsel2.gCancel.Visible = False
            .Gsel2.gDelete.Visible = False
            .Gsel2.gEdit.Visible = False
            .Gsel2.gInsert.Visible = False
            .Gsel2.gOK.Visible = False
            InLoad = False
        End With 'oBhvPlan

    End Sub
    Private Sub GetListItems()
        Dim daItems As New OdbcDataAdapter
        Dim dsItems As New DataSet
        Dim ItemsConnection As New OdbcConnection(strconn)
        Dim ItemsCmd As OdbcCommand
        Dim tq As String = ""
        Dim z As Integer
        Try
            ItemsConnection.Open()
            ItemsCmd = ItemsConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try

        tq = "select factrtitle, abcfactors, factrcount from bwatchlib"
        Try
            ItemsCmd.CommandText = tq
            daItems.SelectCommand = ItemsCmd
            daItems.Fill(dsItems, "bwatchlib")
        Catch ex As Exception
            MsgBox("Error: Unable to access bwatchlib table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select bwatchlib")
        End Try
        If dsItems.Tables("bwatchlib").Rows.Count > 0 Then
            ReDim FactorList(dsItems.Tables("bwatchlib").Rows.Count - 1)
            z = 0
            Dim ItemRow As DataRow
            For Each ItemRow In dsItems.Tables("bwatchlib").Rows
                Me.FactorList(z).factrTitle = ItemRow("factrtitle").trim
                Me.FactorList(z).abcFactors = ItemRow("abcfactors").trim
                Me.FactorList(z).FactrCount = ItemRow("factrcount")
                z = z + 1
            Next
        End If

        tq = "select intervname, when_done, notes from bpreventlib"
        Try
            ItemsCmd.CommandText = tq
            daItems.SelectCommand = ItemsCmd
            daItems.Fill(dsItems, "bpreventlib")
        Catch ex As Exception
            MsgBox("Error: Unable to access bpreventlib table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select bpreventlib")
        End Try
        If dsItems.Tables("bpreventlib").Rows.Count > 0 Then
            ReDim PreventList(dsItems.Tables("bpreventlib").Rows.Count - 1)
            z = 0
            Dim ItemRow As DataRow
            For Each ItemRow In dsItems.Tables("bpreventlib").Rows
                Me.PreventList(z).IntervName = ItemRow("intervname").trim
                Me.PreventList(z).When_Done = ItemRow("when_done").trim
                Me.PreventList(z).Notes = ItemRow("notes").Trim
                z = z + 1
            Next
        End If

        tq = "select type, notes from breplacelib"
        Try
            ItemsCmd.CommandText = tq
            daItems.SelectCommand = ItemsCmd
            daItems.Fill(dsItems, "breplacelib")
        Catch ex As Exception
            MsgBox("Error: Unable to access breplacelib table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select breplacelib")
        End Try
        If dsItems.Tables("breplacelib").Rows.Count > 0 Then
            ReDim ReplaceList(dsItems.Tables("breplacelib").Rows.Count - 1)
            z = 0
            Dim ItemRow As DataRow
            For Each ItemRow In dsItems.Tables("breplacelib").Rows
                Me.ReplaceList(z).Type = ItemRow("type").trim
                Me.ReplaceList(z).Notes = ItemRow("notes").trim
                z = z + 1
            Next
        End If

        tq = "select intervname, notes, restrictiv from bresponselib"
        Try
            ItemsCmd.CommandText = tq
            daItems.SelectCommand = ItemsCmd
            daItems.Fill(dsItems, "bresponselib")
        Catch ex As Exception
            MsgBox("Error: Unable to access bresponselib table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select bresponselib")
        End Try
        If dsItems.Tables("bresponselib").Rows.Count > 0 Then
            ReDim ResponseList(dsItems.Tables("bresponselib").Rows.Count - 1)
            z = 0
            Dim ItemRow As DataRow
            For Each ItemRow In dsItems.Tables("bresponselib").Rows
                Me.ResponseList(z).IntervName = ItemRow("intervname").trim
                Me.ResponseList(z).Notes = ItemRow("notes").trim
                Me.ResponseList(z).Restrictiv = ItemRow("restrictiv")
                z = z + 1
            Next
        End If
        dropconn(ItemsConnection)

    End Sub
 
    Private Sub StartBhvPlanTransaction()
        GetBhvPlanConnection()
        BhvPlanTrans = BhvPlanConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        BhvPlanCmd.Transaction = BhvPlanTrans
        BhvPlanTransCommitted = False
    End Sub
    Private Sub LoadPlanData()
        If BhvPlanTransCommitted Then
            StartBhvPlanTransaction()
        End If
        Dim tq As String = ""
        ' 0. objno, 
        ' 1. title, 
        ' 2. behavexist, 
        ' 3. bprecursor, 
        ' 4. bfreefactr, 
        ' 5. bgenhypoth, 
        ' 6. lesrestric, 
        ' 7. reinfoplan, 
        ' 8. staff_key, 
        ' 9. effective, 
        '10. is_current, 
        '11. status, 
        '12. bhvpln_key 
        If past Then
            tq = "select objno, title, behavexist, bprecursor, bfreefactr, bgenhypoth, lesrestric, reinfoplan, staff_key, effective, is_current, status, bhvpln_key from bhvplans where is_current=0 and client_key=" + openclikey.ToString.Trim
        Else
            tq = "select objno, title, behavexist, bprecursor, bfreefactr, bgenhypoth, lesrestric, reinfoplan, staff_key, effective, is_current, status, bhvpln_key from bhvplans where is_current=1 and client_key=" + openclikey.ToString.Trim
        End If
        Try
            BhvPlanCmd.CommandText = tq
            daBhvPlan.SelectCommand = BhvPlanCmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daBhvPlan)
            daBhvPlan.Fill(dsBhvPlan, "BhvPlan")
            daBhvPlan.InsertCommand = cb.GetInsertCommand()
            Try
                daBhvPlan.UpdateCommand = cb.GetUpdateCommand()
            Catch ex As Exception
                tq = "Update bhvplans set OBJNO=?, TITLE=?, BEHAVEXIST=?, BPRECURSOR=?, BFREEFACTR=?, BGENHYPOTH=?, LESRESTRIC=?, REINFOPLAN=?, STAFF_KEY=?, EFFECTIVE=?, IS_CURRENT=?, STATUS=? WHERE BHVPLN_KEY=?"
                daBhvPlan.UpdateCommand = New OdbcCommand(tq, BhvPlanConnection)
                ' 0. OBJNO, 
                daBhvPlan.UpdateCommand.Parameters.Add("@OBJNO", OdbcType.Char)
                daBhvPlan.UpdateCommand.Parameters(0).SourceColumn = "OBJNO"
                ' 1. TITLE, 
                daBhvPlan.UpdateCommand.Parameters.Add("@TITLE", OdbcType.Char)
                daBhvPlan.UpdateCommand.Parameters(1).SourceColumn = "TITLE"
                ' 2. BEHAVEXIST, 
                daBhvPlan.UpdateCommand.Parameters.Add("@BEHAVEXIST", OdbcType.Bit)
                daBhvPlan.UpdateCommand.Parameters(2).SourceColumn = "BEHAVEXIST"
                ' 3. BPRECURSOR, 
                daBhvPlan.UpdateCommand.Parameters.Add("@BPRECURSOR", OdbcType.Text)
                daBhvPlan.UpdateCommand.Parameters(3).SourceColumn = "BPRECURSOR"
                ' 4. BFREEFACTR, 
                daBhvPlan.UpdateCommand.Parameters.Add("@BFREEFACTR", OdbcType.Text)
                daBhvPlan.UpdateCommand.Parameters(4).SourceColumn = "BFREEFACTR"
                ' 5. BGENHYPOTH, 
                daBhvPlan.UpdateCommand.Parameters.Add("@BGENHYPOTH", OdbcType.Text)
                daBhvPlan.UpdateCommand.Parameters(5).SourceColumn = "BGENHYPOTH"
                ' 6. LESRESTRIC, 
                daBhvPlan.UpdateCommand.Parameters.Add("@LESRESTRIC", OdbcType.Text)
                daBhvPlan.UpdateCommand.Parameters(6).SourceColumn = "LESRESTRIC"
                ' 7. REINFOPLAN, 
                daBhvPlan.UpdateCommand.Parameters.Add("@REINFOPLAN", OdbcType.Text)
                daBhvPlan.UpdateCommand.Parameters(7).SourceColumn = "REINFOPLAN"
                ' 8. STAFF_KEY, 
                daBhvPlan.UpdateCommand.Parameters.Add("@STAFF_KEY", OdbcType.Int)
                daBhvPlan.UpdateCommand.Parameters(8).SourceColumn = "STAFF_KEY"
                ' 9. EFFECTIVE, 
                daBhvPlan.UpdateCommand.Parameters.Add("@EFFECTIVE", OdbcType.DateTime)
                daBhvPlan.UpdateCommand.Parameters(9).SourceColumn = "EFFECTIVE"
                '10. IS_CURRENT, 
                daBhvPlan.UpdateCommand.Parameters.Add("@IS_CURRENT", OdbcType.Bit)
                daBhvPlan.UpdateCommand.Parameters(10).SourceColumn = "IS_CURRENT"
                '11. STATUS, 
                daBhvPlan.UpdateCommand.Parameters.Add("@STATUS", OdbcType.Char)
                daBhvPlan.UpdateCommand.Parameters(11).SourceColumn = "STATUS"
                '12. BHVPLN_KEY 
                daBhvPlan.UpdateCommand.Parameters.Add("@BHVPLN_KEY", OdbcType.Int)
                daBhvPlan.UpdateCommand.Parameters(12).SourceColumn = "BHVPLN_KEY"
                daBhvPlan.UpdateCommand.Transaction = daBhvPlan.InsertCommand.Transaction
            End Try
            Try
                daBhvPlan.DeleteCommand = cb.GetDeleteCommand()
            Catch ex As Exception
                daBhvPlan.DeleteCommand = New OdbcCommand("DELETE bhvplans WHERE bhvpln_key = ?", BhvPlanConnection)
                daBhvPlan.DeleteCommand.Parameters.Add("@bhvpln_key", OdbcType.Int)
                daBhvPlan.DeleteCommand.Parameters(0).Value = "bhvpln_key"
                daBhvPlan.DeleteCommand.Transaction = daBhvPlan.InsertCommand.Transaction
            End Try
        Catch ex As Exception
            MsgBox("Error: Unable to access bhvplans table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select bhvplans")
        End Try

    End Sub
    Private Sub StartTargetTransaction()
        GetBTargetConnection()
        BtargetTrans = BtargetConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        BtargetCmd.Transaction = BtargetTrans
        BtargetTransCommitted = False
    End Sub
    Private Sub LoadTargetData()
        If BtargetTransCommitted Then
            StartTargetTransaction()
        End If
        Dim tq As String = ""
        ' 0. type, 
        ' 1. objno, 
        ' 2. isnull((select hyponumber from hypothes where hypothes.hypothes_key=btargets.hypothes_key),0) as hyponumber, 
        ' 3. str(countt,7,2) as countt, 
        ' 4. targtmunit, 
        ' 5. startdate, 
        ' 6. DateTime, 
        ' 7. sampling, 
        ' 8. hypothes_key, 
        ' 9. notes, 
        '10. datacollec, 
        '11. criterimon, 
        '12. criterilas, 
        '13. criteriper, 
        '14. btarget_key 
        Dim BhvPlanKey As Integer
        If AttendForm.Gsel1.DataGrid.CurrentRowIndex >= 0 Then
            BhvPlanKey = dsBhvPlan.Tables(0).Rows(AttendForm.Gsel1.DataGrid.CurrentRowIndex)(12)
        Else
            BhvPlanKey = dsBhvPlan.Tables(0).Rows(0)(12)
        End If

        tq = "select type, objno, isnull((select hyponumber from hypothes where hypothes.hypothes_key=btargets.hypothes_key),0) as hyponumber, str(countt,7,2) as countt, targtmunit, startdate, datetime, sampling, hypothes_key, notes, datacollec, criterimon, "
        tq = tq + "criterilas, criteriper, btarget_key from btargets where bhvpln_key=" + BhvPlanKey.ToString.Trim
        Try
            BtargetCmd.CommandText = tq
            daBtarget.SelectCommand = BtargetCmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daBtarget)
            daBtarget.Fill(dsBtarget, "BTargets")
            daBtarget.InsertCommand = cb.GetInsertCommand()
            Try
                daBtarget.UpdateCommand = cb.GetUpdateCommand()
            Catch ex As Exception
                MsgBox("Unable to automatically set the UpdateCommand for BTargets", MsgBoxStyle.OkOnly)
            End Try
            Try
                daBtarget.DeleteCommand = cb.GetDeleteCommand()
            Catch ex As Exception
                daBtarget.DeleteCommand = New OdbcCommand("DELETE BTargets WHERE btarget_key = ?", BtargetConnection)
                daBtarget.DeleteCommand.Parameters.Add("@btarget_key", OdbcType.Int)
                daBtarget.DeleteCommand.Parameters(0).Value = "btarget_key"
                daBtarget.DeleteCommand.Transaction = daBtarget.InsertCommand.Transaction
            End Try
        Catch ex As Exception
            MsgBox("Error: Unable to access BTargets table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select BTargets")
        End Try
    End Sub
    Private Sub StartHypoTransaction()
        GetHypoConnection()
        HypoTrans = HypoConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        HypoCmd.Transaction = HypoTrans
        HypoTransCommitted = False
    End Sub
    Private Sub LoadHypoData()
        If HypoTransCommitted Then
            StartHypoTransaction()
        End If
        Dim tq As String = ""

        '0. hyponumber, 
        '1. antecedent, 
        '2. targbehav, 
        '3. bhvpurpose, 
        '4. hypothes_key 

        'Dim BhvPlanKey As Integer
        'If Me.Gsel1.DataGrid.CurrentRowIndex >= 0 Then
        '    BhvPlanKey = dsBhvPlan.Tables(0).Rows(DataGrid1.CurrentRowIndex)(12)
        'Else
        '    BhvPlanKey = dsBhvPlan.Tables(0).Rows(0)(12)
        'End If

        tq = "select hyponumber, antecedent, targbehav, bhvpurpose, hypothes_key from hypothes where client_key=" + openclikey.ToString.Trim
        Try
            HypoCmd.CommandText = tq
            daHypo.SelectCommand = HypoCmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daHypo)
            daHypo.Fill(dsHypo, "Hypos")
            daHypo.InsertCommand = cb.GetInsertCommand()
            Try
                daHypo.UpdateCommand = cb.GetUpdateCommand()
            Catch ex As Exception
                MsgBox("Unable to automatically set the UpdateCommand for hypothes", MsgBoxStyle.OkOnly)
            End Try
            Try
                daHypo.DeleteCommand = cb.GetDeleteCommand()
            Catch ex As Exception
                daHypo.DeleteCommand = New OdbcCommand("DELETE hypothes WHERE hypothes_key = ?", HypoConnection)
                daHypo.DeleteCommand.Parameters.Add("@hypothes_key", OdbcType.Int)
                daHypo.DeleteCommand.Parameters(0).Value = "hypothes_key"
                daHypo.DeleteCommand.Transaction = daHypo.InsertCommand.Transaction
            End Try
        Catch ex As Exception
            MsgBox("Error: Unable to access hypothes table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select hypothes")
        End Try
    End Sub
    Private Sub StartReplaceTransaction()
        GetReplaceConnection()
        ReplaceTrans = ReplaceConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        ReplaceCmd.Transaction = ReplaceTrans
        ReplaceTransCommitted = False
    End Sub
    Private Sub LoadReplacementData()
        If ReplaceTransCommitted Then
            StartReplaceTransaction()
        End If
        Dim tq As String = ""

        '0. type, 
        '1. notes, 
        '2. breplpln_key 

        'Dim BTargetKey as integer
        Dim CurDex As Integer
        If AttendForm.Gsel2.DataGrid.CurrentRowIndex >= 0 Then
            'BTargetKey = dsBtarget.Tables(0).Rows(DataGrid2.CurrentRowIndex)(14)
            CurDex = AttendForm.Gsel2.DataGrid.CurrentRowIndex
        Else
            'BTargetKey = dsBtarget.Tables(0).Rows(0)(12)
            CurDex = 0
        End If
        AttendForm.Gsel4.DataGrid.CaptionText = "Encourage these behaviors to replace " + dsBtarget.Tables(0).Rows(CurDex)(0)
        tq = "select type, notes, breplpln_key from breplaceplan where btarget_key=" + dsBtarget.Tables(0).Rows(CurDex)(14).ToString.Trim
        Try
            ReplaceCmd.CommandText = tq
            daReplace.SelectCommand = ReplaceCmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daReplace)
            daReplace.Fill(dsReplace, "Replace")
            daReplace.InsertCommand = cb.GetInsertCommand()
            Try
                daReplace.UpdateCommand = cb.GetUpdateCommand()
            Catch ex As Exception
                MsgBox("Unable to automatically set the UpdateCommand for Replacethes", MsgBoxStyle.OkOnly)
            End Try
            Try
                daReplace.DeleteCommand = cb.GetDeleteCommand()
            Catch ex As Exception
                daReplace.DeleteCommand = New OdbcCommand("DELETE breplaceplan WHERE breplpln_key = ?", ReplaceConnection)
                daReplace.DeleteCommand.Parameters.Add("@breplpln_key", OdbcType.Int)
                daReplace.DeleteCommand.Parameters(0).Value = "breplpln_key"
                daReplace.DeleteCommand.Transaction = daReplace.InsertCommand.Transaction
            End Try
        Catch ex As Exception
            MsgBox("Error: Unable to access breplaceplan table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select breplaceplan")
        End Try
    End Sub
    Private Sub StartPreventTransaction()
        GetPreventConnection()
        PreventTrans = PreventConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        PreventCmd.Transaction = PreventTrans
        PreventTransCommitted = False
    End Sub
    Private Sub LoadPreventData()
        If PreventTransCommitted Then
            StartPreventTransaction()
        End If
        Dim tq As String = ""

        '0. intervname, 
        '1. when_done, 
        '2. notes, 
        '3. bprevpln_key

        Dim CurDex As Integer
        If AttendForm.Gsel2.DataGrid.CurrentRowIndex >= 0 Then
            CurDex = AttendForm.Gsel2.DataGrid.CurrentRowIndex
        Else
            CurDex = 0
        End If
        tq = "select intervname, when_done, notes, bprevpln_key from bpreventplan where btarget_key=" + dsBtarget.Tables(0).Rows(CurDex)(14).ToString.Trim
        Try
            PreventCmd.CommandText = tq
            daPrevent.SelectCommand = PreventCmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daPrevent)
            daPrevent.Fill(dsPrevent, "Prevent")
            daPrevent.InsertCommand = cb.GetInsertCommand()
            Try
                daPrevent.UpdateCommand = cb.GetUpdateCommand()
            Catch ex As Exception
                MsgBox("Unable to automatically set the UpdateCommand for bpreventplan", MsgBoxStyle.OkOnly)
            End Try
            Try
                daPrevent.DeleteCommand = cb.GetDeleteCommand()
            Catch ex As Exception
                daPrevent.DeleteCommand = New OdbcCommand("DELETE bpreventplan WHERE bprevpln_key = ?", PreventConnection)
                daPrevent.DeleteCommand.Parameters.Add("@bprevpln_key", OdbcType.Int)
                daPrevent.DeleteCommand.Parameters(0).Value = "bprevpln_key"
                daPrevent.DeleteCommand.Transaction = daPrevent.InsertCommand.Transaction
            End Try
        Catch ex As Exception
            MsgBox("Error: Unable to access bpreventplan table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select bpreventplan")
        End Try
    End Sub
    Private Sub StartResponseTransaction()
        GetResponseConnection()
        ResponseTrans = ResponseConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        ResponseCmd.Transaction = ResponseTrans
        ResponseTransCommitted = False
    End Sub
    Private Sub LoadResponseData()
        If ResponseTransCommitted Then
            StartResponseTransaction()
        End If
        Dim tq As String = ""

        '0. intervname, 
        '1. notes, 
        '2. restrictiv, 
        '3. bresppln_key 

        Dim CurDex As Integer
        If AttendForm.Gsel2.DataGrid.CurrentRowIndex >= 0 Then
            CurDex = AttendForm.Gsel2.DataGrid.CurrentRowIndex
        Else
            CurDex = 0
        End If
        AttendForm.Gsel4.DataGrid.CaptionText = AttendForm.Gsel4.DataGrid.CaptionText.Replace("<BTarget>", " " + dsBtarget.Tables(0).Rows(CurDex)(0))
        tq = "select intervname, notes, restrictiv, bresppln_key from bresponseplan where btarget_key=" + dsBtarget.Tables(0).Rows(CurDex)(14).ToString.Trim
        Try
            ResponseCmd.CommandText = tq
            daResponse.SelectCommand = ResponseCmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daResponse)
            daResponse.Fill(dsResponse, "Response")
            daResponse.InsertCommand = cb.GetInsertCommand()
            Try
                daResponse.UpdateCommand = cb.GetUpdateCommand()
            Catch ex As Exception
                MsgBox("Unable to automatically set the UpdateCommand for bResponseplan", MsgBoxStyle.OkOnly)
            End Try
            Try
                daResponse.DeleteCommand = cb.GetDeleteCommand()
            Catch ex As Exception
                daResponse.DeleteCommand = New OdbcCommand("DELETE bResponseplan WHERE bresppln_key = ?", ResponseConnection)
                daResponse.DeleteCommand.Parameters.Add("@bresppln_key", OdbcType.Int)
                daResponse.DeleteCommand.Parameters(0).Value = "bresppln_key"
                daResponse.DeleteCommand.Transaction = daResponse.InsertCommand.Transaction
            End Try
        Catch ex As Exception
            MsgBox("Error: Unable to access bResponseplan table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select bResponseplan")
        End Try
    End Sub
    Private Sub StartABCfactorsTransaction()
        GetABCfactorsConnection()
        ABCfactorsTrans = ABCfactorsConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        ABCfactorsCmd.Transaction = ABCfactorsTrans
        ABCfactorsTransCommitted = False
    End Sub
    Private Sub LoadABCfactorsData()
        If ABCfactorsTransCommitted Then
            StartABCfactorsTransaction()
        End If
        Dim tq As String = ""

        '0. factorname, 
        '1. abcfactors, 
        '2. factrcount, 
        '3. bwatch_key 

        Dim CurDex As Integer
        If AttendForm.Gsel2.DataGrid.CurrentRowIndex >= 0 Then
            CurDex = AttendForm.Gsel2.DataGrid.CurrentRowIndex
        Else
            CurDex = 0
        End If
        tq = "select factorname, abcfactors, factrcount, bwatch_key from bwatch where btarget_key=" + dsBtarget.Tables(0).Rows(CurDex)(14).ToString.Trim
        Try
            ABCfactorsCmd.CommandText = tq
            daABCfactors.SelectCommand = ABCfactorsCmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daABCfactors)
            daABCfactors.Fill(dsABCfactors, "ABCfactors")
            daABCfactors.InsertCommand = cb.GetInsertCommand()
            Try
                daABCfactors.UpdateCommand = cb.GetUpdateCommand()
            Catch ex As Exception
                MsgBox("Unable to automatically set the UpdateCommand for bwatch", MsgBoxStyle.OkOnly)
            End Try
            Try
                daABCfactors.DeleteCommand = cb.GetDeleteCommand()
            Catch ex As Exception
                daABCfactors.DeleteCommand = New OdbcCommand("DELETE bwatch WHERE bwatch_key = ?", ABCfactorsConnection)
                daABCfactors.DeleteCommand.Parameters.Add("@bwatch_key", OdbcType.Int)
                daABCfactors.DeleteCommand.Parameters(0).Value = "bwatch_key"
                daABCfactors.DeleteCommand.Transaction = daABCfactors.InsertCommand.Transaction
            End Try
        Catch ex As Exception
            MsgBox("Error: Unable to access bwatch table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select bwatch")
        End Try
    End Sub
    Private Sub StartOtherCompTransaction()
        GetOtherCompConnection()
        OtherCompTrans = OtherCompConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        OtherCompCmd.Transaction = OtherCompTrans
        OtherCompTransCommitted = False
    End Sub
    Private Sub LoadOtherCompData()
        If OtherCompTransCommitted Then
            StartOtherCompTransaction()
        End If
        Dim tq As String = ""

        '  1. recommendations.title, 
        '  2. status, 
        '  3. rtype, 
        '  4. number, 
        '  5. rtrim(staff.ffirst)+' '+staff.llast as staffull
        '  6. recommendations.discipline, 
        '  7. recommendations.asection_key
        '  8. '' as assessments.title, 
        '  9. '' as assessment_section_done.sectioname,
        ' 10. recommendations.staff_key
        ' 11. recommendations.tobj_key
        ' 12. recommendations.sobj_key
        ' 13. recommendations.assisdev_key
        ' 14. recommendations.goal_key
        ' 15. recommendations.accepted
        ' 16. recommendations.declined
        ' 17. recommendations.recommendation
        ' 18. recommendations.rationale
        ' 19. recommendations.recomend_key

        Dim CurDex As Integer
        If AttendForm.Gsel1.DataGrid.CurrentRowIndex >= 0 Then
            CurDex = AttendForm.Gsel1.DataGrid.CurrentRowIndex
        Else
            CurDex = 0
        End If
        tq = "select recommendations.title, recommendations.status, 'Approach/Strategy' as rtype, space(35) "
        tq = tq + "as number, rtrim(staff.ffirst)+' '+staff.llast as staffull, recommendations.discipline, recommendations.asection_key, '' as title, "
        tq = tq + "'' as sectioname, recommendations.staff_key, recommendations.tobj_key, recommendations.sobj_key, recommendations.assisdev_key, recommendations.goal_key, "
        tq = tq + "recommendations.accepted, recommendations.declined, recommendations.recommendation, recommendations.rationale, recommendations.recomend_key from recommendations left outer "
        tq = tq + "join staff on staff.staff_key=recommendations.staff_key where recommendations.rtype='Approach/Strategy' and recommendations.bhvpln_key=" + dsBhvPlan.Tables(0).Rows(CurDex)(12).ToString.Trim

        Try
            OtherCompCmd.CommandText = tq
            daOtherComp.SelectCommand = OtherCompCmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daOtherComp)
            daOtherComp.Fill(dsOtherComp, "OtherComp")
            daOtherComp.InsertCommand = cb.GetInsertCommand()
            Try
                daOtherComp.UpdateCommand = cb.GetUpdateCommand()
            Catch ex As Exception
                tq = "update recommendations set title=?, status=?, rtype=?, discipline=?, staff_key=?, tobj_key=?, sobj_key=?, assisdev_key=?, goal_key=?, accepted=?, declined=?, recommendation=?, rationale=?, where recomend_key=?"
                daOtherComp.UpdateCommand = New OdbcCommand(tq, OtherCompConnection)

                '  1. TITLE, 
                daOtherComp.UpdateCommand.Parameters.Add("@TITLE", OdbcType.Char)
                daOtherComp.UpdateCommand.Parameters(0).SourceColumn = "TITLE"
                '  2. STATUS, 
                daOtherComp.UpdateCommand.Parameters.Add("@STATUS", OdbcType.Char)
                daOtherComp.UpdateCommand.Parameters(1).SourceColumn = "STATUS"
                '  3. RTYPE, 
                daOtherComp.UpdateCommand.Parameters.Add("@RTYPE", OdbcType.Char)
                daOtherComp.UpdateCommand.Parameters(2).SourceColumn = "RTYPE"
                '  6. DISCIPLINE, 
                daOtherComp.UpdateCommand.Parameters.Add("@DISCIPLINE", OdbcType.Char)
                daOtherComp.UpdateCommand.Parameters(3).SourceColumn = "DISCIPLINE"
                ' 10. STAFF_KEY,
                daOtherComp.UpdateCommand.Parameters.Add("@STAFF_KEY", OdbcType.Int)
                daOtherComp.UpdateCommand.Parameters(4).SourceColumn = "STAFF_KEY"
                ' 11. TOBJ_KEY,
                daOtherComp.UpdateCommand.Parameters.Add("@TOBJ_KEY", OdbcType.Int)
                daOtherComp.UpdateCommand.Parameters(5).SourceColumn = "TOBJ_KEY"
                ' 12. SOBJ_KEY,
                daOtherComp.UpdateCommand.Parameters.Add("@SOBJ_KEY", OdbcType.Int)
                daOtherComp.UpdateCommand.Parameters(6).SourceColumn = "SOBJ_KEY"
                ' 13. ASSISDEV_KEY,
                daOtherComp.UpdateCommand.Parameters.Add("@ASSISDEV_KEY", OdbcType.Int)
                daOtherComp.UpdateCommand.Parameters(7).SourceColumn = "ASSISDEV_KEY"
                ' 14. GOAL_KEY,
                daOtherComp.UpdateCommand.Parameters.Add("@GOAL_KEY", OdbcType.Int)
                daOtherComp.UpdateCommand.Parameters(8).SourceColumn = "GOAL_KEY"
                ' 15. ACCEPTED,
                daOtherComp.UpdateCommand.Parameters.Add("@ACCEPTED", OdbcType.Bit)
                daOtherComp.UpdateCommand.Parameters(9).SourceColumn = "ACCEPTED"
                ' 16. DECLINED,
                daOtherComp.UpdateCommand.Parameters.Add("@DECLINED", OdbcType.Bit)
                daOtherComp.UpdateCommand.Parameters(10).SourceColumn = "DECLINED"
                ' 17. RECOMMENDATION,
                daOtherComp.UpdateCommand.Parameters.Add("@RECOMMENDATION", OdbcType.Text)
                daOtherComp.UpdateCommand.Parameters(11).SourceColumn = "RECOMMENDATION"
                ' 18. RATIONALE,
                daOtherComp.UpdateCommand.Parameters.Add("@RATIONALE", OdbcType.Text)
                daOtherComp.UpdateCommand.Parameters(12).SourceColumn = "RATIONALE"
                ' 19. RECOMEND_KEY,
                daOtherComp.UpdateCommand.Parameters.Add("@RECOMEND_KEY", OdbcType.Int)
                daOtherComp.UpdateCommand.Parameters(13).SourceColumn = "RECOMEND_KEY"
                daOtherComp.UpdateCommand.Transaction = daOtherComp.InsertCommand.Transaction
            End Try
            Try
                daOtherComp.DeleteCommand = cb.GetDeleteCommand()
            Catch ex As Exception
                daOtherComp.DeleteCommand = New OdbcCommand("DELETE recommendations WHERE recomend_key = ?", OtherCompConnection)
                daOtherComp.DeleteCommand.Parameters.Add("@recomend_key", OdbcType.Int)
                daOtherComp.DeleteCommand.Parameters(0).Value = "recomend_key"
                daOtherComp.DeleteCommand.Transaction = daOtherComp.InsertCommand.Transaction
            End Try
        Catch ex As Exception
            MsgBox("Error: Unable to access recommendations table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select recommendations")
        End Try
    End Sub

    Private Function GetBhvPlanConnection() As OdbcConnection
        Try
            BhvPlanConnection.Open()
            BhvPlanCmd = BhvPlanConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return BhvPlanConnection

    End Function
    Private Function GetBTargetConnection() As OdbcConnection
        Try
            BtargetConnection.Open()
            BtargetCmd = BtargetConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return BtargetConnection

    End Function
    Private Function GetHypoConnection() As OdbcConnection
        Try
            HypoConnection.Open()
            HypoCmd = HypoConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return HypoConnection

    End Function
    Private Function GetReplaceConnection() As OdbcConnection
        Try
            ReplaceConnection.Open()
            ReplaceCmd = ReplaceConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return ReplaceConnection

    End Function
    Private Function GetPreventConnection() As OdbcConnection
        Try
            PreventConnection.Open()
            PreventCmd = PreventConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return PreventConnection

    End Function
    Private Function GetResponseConnection() As OdbcConnection
        Try
            ResponseConnection.Open()
            ResponseCmd = ResponseConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return ResponseConnection

    End Function
    Private Function GetABCfactorsConnection() As OdbcConnection
        Try
            ABCfactorsConnection.Open()
            ABCfactorsCmd = ABCfactorsConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return ABCfactorsConnection

    End Function
    Private Function GetOtherCompConnection() As OdbcConnection
        Try
            OtherCompConnection.Open()
            OtherCompCmd = OtherCompConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Connection")
        End Try
        Return OtherCompConnection

    End Function

    Private Sub PerformLogicBindings()
        With oBhvPlan
            AddHandler .TabControl1.SelectedIndexChanged, AddressOf ActionOn_TabControl1_SelectedIndexChanged
            AddHandler .TabPage1.Click, AddressOf ActionOn_TabPage1_Click
            AddHandler .TabPage2.Click, AddressOf ActionOn_TabPage2_Click
            AddHandler .TabPage3.Click, AddressOf ActionOn_TabPage3_Click
            AddHandler .TabPage4.Click, AddressOf ActionOn_TabPage4_Click
            AddHandler .TabPage5.Click, AddressOf ActionOn_TabPage5_Click
            AddHandler .TabPage6.Click, AddressOf ActionOn_TabPage6_Click
            AddHandler .TabPage7.Click, AddressOf ActionOn_TabPage7_Click
            AddHandler .GSel1.gInsert.Click, AddressOf ActionOn_Gsel1_Insert_Click
            AddHandler .GSel1.gEdit.Click, AddressOf ActionOn_Gsel1_Edit_Click
            AddHandler .GSel1.gDelete.Click, AddressOf ActionOn_Gsel1_Delete_Click
            AddHandler .GSel1.gOK.Click, AddressOf ActionOn_Gsel1_OK_Click
            AddHandler .GSel1.gCancel.Click, AddressOf ActionOn_Gsel1_Cancel_Click
            AddHandler .GSel1.DataGrid.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gInsert.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gEdit.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gDelete.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gOK.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gCancel.GotFocus, AddressOf ActionDisableSpellChkr

            AddHandler .GSel2.gInsert.Click, AddressOf ActionOn_Gsel2_Insert_Click
            AddHandler .GSel2.gEdit.Click, AddressOf ActionOn_Gsel2_Edit_Click
            AddHandler .GSel2.gDelete.Click, AddressOf ActionOn_Gsel2_Delete_Click
            AddHandler .GSel2.gOK.Click, AddressOf ActionOn_Gsel2_OK_Click
            AddHandler .GSel2.gCancel.Click, AddressOf ActionOn_Gsel2_Cancel_Click
            AddHandler .GSel2.DataGrid.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gInsert.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gEdit.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gDelete.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gOK.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel2.gCancel.GotFocus, AddressOf ActionDisableSpellChkr

            AddHandler .GSel3.gInsert.Click, AddressOf ActionOn_Gsel3_Insert_Click
            AddHandler .GSel3.gEdit.Click, AddressOf ActionOn_Gsel3_Edit_Click
            AddHandler .GSel3.gDelete.Click, AddressOf ActionOn_Gsel3_Delete_Click
            AddHandler .GSel3.gOK.Click, AddressOf ActionOn_Gsel3_OK_Click
            AddHandler .GSel3.gCancel.Click, AddressOf ActionOn_Gsel3_Cancel_Click
            AddHandler .GSel3.DataGrid.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel3.gInsert.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel3.gEdit.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel3.gDelete.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel3.gOK.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel3.gCancel.GotFocus, AddressOf ActionDisableSpellChkr

            AddHandler .GSel4.gInsert.Click, AddressOf ActionOn_Gsel4_Insert_Click
            AddHandler .GSel4.gEdit.Click, AddressOf ActionOn_Gsel4_Edit_Click
            AddHandler .GSel4.gDelete.Click, AddressOf ActionOn_Gsel4_Delete_Click
            AddHandler .GSel4.gOK.Click, AddressOf ActionOn_Gsel4_OK_Click
            AddHandler .GSel4.gCancel.Click, AddressOf ActionOn_Gsel4_Cancel_Click
            AddHandler .GSel4.DataGrid.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel4.gInsert.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel4.gEdit.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel4.gDelete.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel4.gOK.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel4.gCancel.GotFocus, AddressOf ActionDisableSpellChkr

            AddHandler .GSel5.gInsert.Click, AddressOf ActionOn_Gsel5_Insert_Click
            AddHandler .GSel5.gEdit.Click, AddressOf ActionOn_Gsel5_Edit_Click
            AddHandler .GSel5.gDelete.Click, AddressOf ActionOn_Gsel5_Delete_Click
            AddHandler .GSel5.gOK.Click, AddressOf ActionOn_Gsel5_OK_Click
            AddHandler .GSel5.gCancel.Click, AddressOf ActionOn_Gsel5_Cancel_Click
            AddHandler .GSel5.DataGrid.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel5.gInsert.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel5.gEdit.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel5.gDelete.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel5.gOK.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel5.gCancel.GotFocus, AddressOf ActionDisableSpellChkr

            AddHandler .GSel6.gInsert.Click, AddressOf ActionOn_Gsel6_Insert_Click
            AddHandler .GSel6.gEdit.Click, AddressOf ActionOn_Gsel6_Edit_Click
            AddHandler .GSel6.gDelete.Click, AddressOf ActionOn_Gsel6_Delete_Click
            AddHandler .GSel6.gOK.Click, AddressOf ActionOn_Gsel6_OK_Click
            AddHandler .GSel6.gCancel.Click, AddressOf ActionOn_Gsel6_Cancel_Click
            AddHandler .GSel6.DataGrid.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel6.gInsert.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel6.gEdit.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel6.gDelete.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel6.gOK.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel6.gCancel.GotFocus, AddressOf ActionDisableSpellChkr

            AddHandler .GSel7.gInsert.Click, AddressOf ActionOn_Gsel7_Insert_Click
            AddHandler .GSel7.gEdit.Click, AddressOf ActionOn_Gsel7_Edit_Click
            AddHandler .GSel7.gDelete.Click, AddressOf ActionOn_Gsel7_Delete_Click
            AddHandler .GSel7.gOK.Click, AddressOf ActionOn_Gsel7_OK_Click
            AddHandler .GSel7.gCancel.Click, AddressOf ActionOn_Gsel7_Cancel_Click
            AddHandler .GSel7.DataGrid.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel7.gInsert.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel7.gEdit.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel7.gDelete.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel7.gOK.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel7.gCancel.GotFocus, AddressOf ActionDisableSpellChkr

            AddHandler .GSel8.gInsert.Click, AddressOf ActionOn_Gsel8_Insert_Click
            AddHandler .GSel8.gEdit.Click, AddressOf ActionOn_Gsel8_Edit_Click
            AddHandler .GSel8.gDelete.Click, AddressOf ActionOn_Gsel8_Delete_Click
            AddHandler .GSel8.gOK.Click, AddressOf ActionOn_Gsel8_OK_Click
            AddHandler .GSel8.gCancel.Click, AddressOf ActionOn_Gsel8_Cancel_Click
            AddHandler .GSel8.DataGrid.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel8.gInsert.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel8.gEdit.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel8.gDelete.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel8.gOK.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel8.gCancel.GotFocus, AddressOf ActionDisableSpellChkr

            AddHandler .ComboBox1.SelectedIndexChanged, AddressOf ActionOn_ComboBox1_SelectedIndexChanged
            AddHandler .ComboBox2.SelectedIndexChanged, AddressOf ActionOn_ComboBox2_SelectedIndexChanged
            AddHandler .hdsEditBox1.GotFocus, AddressOf ActionOn_hdsEditBox1_GotFocus
            AddHandler .hdsEditBox2.GotFocus, AddressOf ActionOn_hdsEditBox2_GotFocus
            AddHandler .hdsEditBox3.GotFocus, AddressOf ActionOn_hdsEditBox3_GotFocus
            AddHandler .TextBox1.GotFocus, AddressOf ActionOn_TextBox1_GotFocus
            AddHandler .TextBox2.GotFocus, AddressOf ActionOn_TextBox2_GotFocus
            AddHandler .TextBox5.GotFocus, AddressOf ActionOn_TextBox5_GotFocus
            AddHandler .TextBox6.GotFocus, AddressOf ActionOn_TextBox6_GotFocus
            AddHandler .TextBox7.GotFocus, AddressOf ActionOn_TextBox7_GotFocus
            AddHandler .TextBox8.GotFocus, AddressOf ActionOn_TextBox8_GotFocus
            AddHandler .TextBox9.TextChanged, AddressOf ActionOn_TextBox9_TextChanged
            AddHandler .TextBox10.GotFocus, AddressOf ActionOn_TextBox10_GotFocus
            AddHandler .TextBox11.GotFocus, AddressOf ActionOn_TextBox11_GotFocus

            AddHandler .ComboBox1.GotFocus, AddressOf ActionOn_TextBox11_GotFocus
            AddHandler .ComboBox2.GotFocus, AddressOf ActionOn_TextBox11_GotFocus
            AddHandler .Check1.GotFocus, AddressOf ActionOn_TextBox11_GotFocus
            AddHandler .DateTimePicker1.GotFocus, AddressOf ActionOn_TextBox11_GotFocus
            AddHandler .TextBox1.GotFocus, AddressOf ActionOn_TextBox11_GotFocus
            AddHandler .NumericUpDown1.GotFocus, AddressOf ActionOn_TextBox11_GotFocus
            AddHandler .NumericUpDown2.GotFocus, AddressOf ActionOn_TextBox11_GotFocus
            AddHandler .Combo1.GotFocus, AddressOf ActionOn_TextBox11_GotFocus
            AddHandler .Combo2.GotFocus, AddressOf ActionOn_TextBox11_GotFocus
            AddHandler .CheckBox2.GotFocus, AddressOf ActionOn_TextBox11_GotFocus

        End With 'oBhvPlan
    End Sub

    Friend Sub ActionOn_TabControl1_SelectedIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs)

        If Not InLoad Then
            With oBhvPlan
                If .TabControl1.SelectedTab.Text.Trim Is "Plans" Then
                    .GSel2.DataGrid.Visible = False
                    .GSel2.gInsert.Visible = False
                    .GSel2.gEdit.Visible = False
                    .GSel2.gDelete.Visible = False
                    .GSel2.gOK.Visible = False
                    .GSel2.gCancel.Visible = False
                ElseIf .TabControl1.SelectedTab.Text.Trim Is "Targets" Then
                    .GSel2.DataGrid.Visible = True
                    .GSel2.gInsert.Visible = True
                    .GSel2.gEdit.Visible = True
                    .GSel2.gDelete.Visible = True
                    .GSel2.gOK.Visible = False
                    .GSel2.gCancel.Visible = False
                ElseIf .TabControl1.SelectedTab.Text.Trim Is "Replacement" Then
                    .GSel2.DataGrid.Visible = True
                    .GSel2.gInsert.Visible = True
                    .GSel2.gEdit.Visible = True
                    .GSel2.gDelete.Visible = True
                    .GSel2.gOK.Visible = False
                    .GSel2.gCancel.Visible = False
                ElseIf .TabControl1.SelectedTab.Text.Trim Is "Preventive" Then
                    .GSel2.DataGrid.Visible = True
                    .GSel2.gInsert.Visible = True
                    .GSel2.gEdit.Visible = True
                    .GSel2.gDelete.Visible = True
                    .GSel2.gOK.Visible = False
                    .GSel2.gCancel.Visible = False
                ElseIf .TabControl1.SelectedTab.Text.Trim Is "Responses" Then
                    .GSel2.DataGrid.Visible = True
                    .GSel2.gInsert.Visible = True
                    .GSel2.gEdit.Visible = True
                    .GSel2.gDelete.Visible = True
                    .GSel2.gOK.Visible = False
                    .GSel2.gCancel.Visible = False
                ElseIf .TabControl1.SelectedTab.Text.Trim Is "ABC Factors" Then
                    .GSel2.DataGrid.Visible = True
                    .GSel2.gInsert.Visible = True
                    .GSel2.gEdit.Visible = True
                    .GSel2.gDelete.Visible = True
                    .GSel2.gOK.Visible = False
                    .GSel2.gCancel.Visible = False
                ElseIf .TabControl1.SelectedTab.Text.Trim Is "Other Components" Then
                    .GSel2.DataGrid.Visible = False
                    .GSel2.gInsert.Visible = False
                    .GSel2.gEdit.Visible = False
                    .GSel2.gDelete.Visible = False
                    .GSel2.gOK.Visible = False
                    .GSel2.gCancel.Visible = False
                End If
            End With 'oBhvPlan
        End If
    End Sub 'ActionOnTabControl1_SelectedIndexChanged
    Friend Sub ActionOn_TabPage1_Click(ByVal sender As Object, ByVal e As System.EventArgs)

        With oBhvPlan
            .GSel2.DataGrid.Visible = False
            .GSel2.gInsert.Visible = False
            .GSel2.gEdit.Visible = False
            .GSel2.gDelete.Visible = False
            .GSel2.gOK.Visible = False
            .GSel2.gCancel.Visible = False
        End With 'oBhvPlan

    End Sub 'ActionOnTabPage1_Click

    Friend Sub ActionOn_TabPage2_Click(ByVal sender As Object, ByVal e As System.EventArgs)

        With oBhvPlan
            .GSel2.DataGrid.Visible = True
            .GSel2.gInsert.Visible = True
            .GSel2.gEdit.Visible = True
            .GSel2.gDelete.Visible = True
            .GSel2.gOK.Visible = True
            .GSel2.gCancel.Visible = True
        End With 'oBhvPlan

    End Sub 'ActionOnTabPage2_Click

    Friend Sub ActionOn_TabPage3_Click(ByVal sender As Object, ByVal e As System.EventArgs)

        With oBhvPlan
            .GSel2.DataGrid.Visible = True
            .GSel2.gInsert.Visible = True
            .GSel2.gEdit.Visible = True
            .GSel2.gDelete.Visible = True
            .GSel2.gOK.Visible = True
            .GSel2.gCancel.Visible = True
        End With 'oBhvPlan

    End Sub 'ActionOnTabPage3_Click

    Friend Sub ActionOn_TabPage4_Click(ByVal sender As Object, ByVal e As System.EventArgs)

        With oBhvPlan
            .GSel2.DataGrid.Visible = True
            .GSel2.gInsert.Visible = True
            .GSel2.gEdit.Visible = True
            .GSel2.gDelete.Visible = True
            .GSel2.gOK.Visible = True
            .GSel2.gCancel.Visible = True
        End With 'oBhvPlan

    End Sub 'ActionOnTabPage4_Click

    Friend Sub ActionOn_TabPage5_Click(ByVal sender As Object, ByVal e As System.EventArgs)

        With oBhvPlan
            .GSel2.DataGrid.Visible = True
            .GSel2.gInsert.Visible = True
            .GSel2.gEdit.Visible = True
            .GSel2.gDelete.Visible = True
            .GSel2.gOK.Visible = True
            .GSel2.gCancel.Visible = True
        End With 'oBhvPlan

    End Sub 'ActionOnTabPage5_Click

    Friend Sub ActionOn_TabPage6_Click(ByVal sender As Object, ByVal e As System.EventArgs)

        With oBhvPlan
            .GSel2.DataGrid.Visible = True
            .GSel2.gInsert.Visible = True
            .GSel2.gEdit.Visible = True
            .GSel2.gDelete.Visible = True
            .GSel2.gOK.Visible = True
            .GSel2.gCancel.Visible = True
        End With 'oBhvPlan

    End Sub 'ActionOnTabPage6_Click

    Friend Sub ActionOn_TabPage7_Click(ByVal sender As Object, ByVal e As System.EventArgs)

        With oBhvPlan
            .GSel2.DataGrid.Visible = False
            .GSel2.gInsert.Visible = False
            .GSel2.gEdit.Visible = False
            .GSel2.gDelete.Visible = False
            .GSel2.gOK.Visible = False
            .GSel2.gCancel.Visible = False
        End With 'oBhvPlan

    End Sub 'ActionOnTabPage7_Click

    Friend Sub ActionOn_Gsel1_DataGrid_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs)

        With oBhvPlan
            .BindingContext(dsBtarget.Tables("Btargets")).EndCurrentEdit()
            daBtarget.Update(dsBtarget.Tables("Btargets"))
            dsBtarget.Clear()
            LoadTargetData()
            .GSel2.DataGrid.Refresh()

            .BindingContext(dsHypo.Tables("Hypos")).EndCurrentEdit()
            daHypo.Update(dsHypo.Tables("Hypos"))
            dsHypo.Clear()
            LoadHypoData()
            .GSel3.DataGrid.Refresh()

            .BindingContext(dsReplace.Tables("Replace")).EndCurrentEdit()
            daReplace.Update(dsReplace.Tables("Replace"))
            dsReplace.Clear()
            LoadReplacementData()
            .GSel4.DataGrid.Refresh()

            .BindingContext(dsPrevent.Tables("Prevent")).EndCurrentEdit()
            daPrevent.Update(dsPrevent.Tables("Prevent"))
            dsPrevent.Clear()
            LoadPreventData()
            .GSel5.DataGrid.Refresh()

            .BindingContext(dsResponse.Tables("Response")).EndCurrentEdit()
            daResponse.Update(dsResponse.Tables("Response"))
            dsResponse.Clear()
            LoadResponseData()
            .GSel6.DataGrid.Refresh()

            .BindingContext(dsABCfactors.Tables("ABCfactors")).EndCurrentEdit()
            daABCfactors.Update(dsABCfactors.Tables("ABCfactors"))
            dsABCfactors.Clear()
            LoadABCfactorsData()
            .GSel7.DataGrid.Refresh()

            .BindingContext(dsOtherComp.Tables("OtherComp")).EndCurrentEdit()
            daOtherComp.Update(dsOtherComp.Tables("OtherComp"))
            dsOtherComp.Clear()
            LoadOtherCompData()
            .GSel8.DataGrid.Refresh()

            Dim rat As Integer
            For rat = 0 To allStaff.GetUpperBound(0)
                If dsBhvPlan.Tables(0).Rows(Math.Max(0, .GSel1.DataGrid.CurrentRowIndex))(0) = allStaff(rat).StaffKey Then
                    .ComboBox1.SelectedIndex = rat
                    Exit For
                End If
            Next
            For rat = 0 To .ComboBox2.Items.Count - 1
                If .ComboBox2.Items(rat) = dsBhvPlan.Tables(0).Rows(Math.Max(0, .GSel1.DataGrid.CurrentRowIndex))(11) Then
                    .ComboBox2.SelectedIndex = rat
                    Exit For
                End If
            Next
        End With 'oBhvPlan

    End Sub 'ActionOnDataGrid1_CurrentCellChanged

    Friend Sub ActionOn_Gsel2_DataGrid_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs)

        With oBhvPlan
            .BindingContext(dsHypo.Tables("Hypos")).EndCurrentEdit()
            daHypo.Update(dsHypo.Tables("Hypos"))
            dsHypo.Clear()
            LoadHypoData()
            .GSel3.DataGrid.Refresh()

            .BindingContext(dsReplace.Tables("Replace")).EndCurrentEdit()
            daReplace.Update(dsReplace.Tables("Replace"))
            dsReplace.Clear()
            LoadReplacementData()
            .GSel4.DataGrid.Refresh()

            .BindingContext(dsPrevent.Tables("Prevent")).EndCurrentEdit()
            daPrevent.Update(dsPrevent.Tables("Prevent"))
            dsPrevent.Clear()
            LoadPreventData()
            .GSel5.DataGrid.Refresh()

            .BindingContext(dsResponse.Tables("Response")).EndCurrentEdit()
            daResponse.Update(dsResponse.Tables("Response"))
            dsResponse.Clear()
            LoadResponseData()
            .GSel6.DataGrid.Refresh()

            .BindingContext(dsABCfactors.Tables("ABCfactors")).EndCurrentEdit()
            daABCfactors.Update(dsABCfactors.Tables("ABCfactors"))
            dsABCfactors.Clear()
            LoadABCfactorsData()
            .GSel7.DataGrid.Refresh()
        End With 'oBhvPlan

    End Sub 'ActionOnDataGrid2_CurrentCellChanged

    Friend Sub ActionDisableSpellChkr(ByVal sender As Object, ByVal e As System.EventArgs)

        oBhvPlan.btnSpellChkr.Enabled = False

    End Sub 'ActionDisableSpellChkr

    Friend Sub ActionOn_ComboBox1_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        If InEditOrInsert Then
            Dim rat As Integer
            For rat = 0 To allStaff.GetUpperBound(0)
                If allStaff(rat).StaffName = oBhvPlan.ComboBox1.Items(oBhvPlan.ComboBox1.SelectedIndex) Then
                    dsBhvPlan.Tables(0).Rows(Math.Max(0, oBhvPlan.GSel1.DataGrid.CurrentRowIndex))(0) = allStaff(rat).StaffKey
                    Exit For
                End If
            Next
        End If

    End Sub 'ActionOnComboBox1_SelectedIndexChanged

    Friend Sub ActionOn_ComboBox2_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        If InEditOrInsert Then
            dsBhvPlan.Tables(0).Rows(Math.Max(0, oBhvPlan.GSel1.DataGrid.CurrentRowIndex))(11) = _
                oBhvPlan.ComboBox2.Items(oBhvPlan.ComboBox2.SelectedIndex).Trim
        End If

    End Sub 'ActionOnComboBox2_SelectedIndexChanged

    Friend Sub ActionOn_Gsel1_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBhvPlan
            .GSel1.gDelete.Visible = False
            .GSel1.gInsert.Visible = False
            .GSel1.gEdit.Visible = False
            .GSel1.gOK.Visible = True
            .GSel1.gCancel.Visible = True
            .GSel1.DataGrid.ReadOnly = False
            .GSel1.DataGrid.AllowNavigation = True
            .GSel1.DataGrid.Enabled = True
            Try
                .BindingContext(dsBhvPlan.Tables(0)).EndCurrentEdit()
                .BindingContext(dsBhvPlan.Tables(0)).Position = .BindingContext(dsBhvPlan.Tables(0)).Count - 1
                .BindingContext(dsBhvPlan.Tables(0)).AddNew()
                .BindingContext(dsBhvPlan.Tables(0)).Position = .BindingContext(dsBhvPlan.Tables(0)).Count - 1
                'Determine the type of each column in the dataset
                'and set it to the proper initial value
                '------------------------------------------------
                Dim NewRowDex As Integer = .BindingContext(dsBhvPlan.Tables(0)).Position
                ActionOnInitDataSet(dsBhvPlan, NewRowDex)

                .GSel1.DataGrid.CurrentRowIndex = .BindingContext(dsBhvPlan.Tables(0)).Count - 1
                .GSel1.DataGrid.Refresh()
                dsBhvPlan.Tables("BhvPlan").Rows(.GSel1.DataGrid.CurrentRowIndex)(dsBhvPlan.Tables(0).Columns.Count - 1) = GetaKey("bhvplans")
                BhvPlan_Enabler(True)
            Catch ex As Exception

            End Try
        End With 'oBhvPlan

    End Sub 'ActionOn_g1Insert_Click

    Friend Sub ActionOn_Gsel1_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBhvPlan
            dsBhvPlan.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex).BeginEdit()
            .GSel1.DataGrid.ReadOnly = False
            .GSel1.DataGrid.AllowNavigation = False
            .GSel1.DataGrid.Enabled = True
            .GSel1.DataGrid.Enabled = False
            .GSel1.gDelete.Visible = False
            .GSel1.gInsert.Visible = False
            .GSel1.gEdit.Visible = False
            .GSel1.gOK.Visible = True
            .GSel1.gCancel.Visible = True
        End With 'oBhvPlan

        BhvPlan_Enabler(True)

    End Sub 'ActionOn_g1Edit_Click

    Friend Sub ActionOn_Gsel1_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBhvPlan
            .BindingContext(dsBhvPlan.Tables(0)).RemoveAt(.GSel1.DataGrid.CurrentRowIndex)
            dsBhvPlan.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex).EndEdit()
            daBhvPlan.Update(dsBhvPlan.Tables(0))
            .GSel1.gInsert.Enabled = CanInsertPlans
            .GSel1.gEdit.Enabled = dsBhvPlan.Tables(0).Rows.Count > 0 AndAlso CanEditPlans
            .GSel1.gDelete.Enabled = dsBhvPlan.Tables(0).Rows.Count > 0 AndAlso CanDeletePlans
        End With 'oBhvPlan

    End Sub 'ActionOn_g1Delete_Click

    Friend Sub ActionOn_Gsel1_OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBhvPlan
            dsBhvPlan.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex).EndEdit()
            daBhvPlan.Update(dsBhvPlan.Tables(0))
            .GSel1.gDelete.Visible = True
            .GSel1.gInsert.Visible = True
            .GSel1.gEdit.Visible = True
            .GSel1.gOK.Visible = False
            .GSel1.gCancel.Visible = False
            .GSel1.gInsert.Enabled = CanInsertPlans
            .GSel1.gEdit.Enabled = dsBhvPlan.Tables(0).Rows.Count > 0 AndAlso CanEditPlans
            .GSel1.gDelete.Enabled = dsBhvPlan.Tables(0).Rows.Count > 0 AndAlso CanDeletePlans
        End With 'oBhvPlan

        BhvPlan_Enabler(False)

    End Sub 'ActionOn_g1OK_Click

    Friend Sub ActionOn_Gsel1_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBhvPlan
            .BindingContext(dsBhvPlan.Tables(0)).CancelCurrentEdit()
            dsBhvPlan.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex).RejectChanges()
            If inedit Then
                dsBhvPlan.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex).CancelEdit()
            Else
                .BindingContext(dsBhvPlan.Tables(0)).RemoveAt(.GSel1.DataGrid.CurrentRowIndex)
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel1.DataGrid.DataSource, .GSel1.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel1.DataGrid.Refresh()
            .GSel1.gDelete.Visible = True
            .GSel1.gInsert.Visible = True
            .GSel1.gEdit.Visible = True
            .GSel1.gInsert.Enabled = CanInsertPlans
            .GSel1.gEdit.Enabled = dsBhvPlan.Tables(0).Rows.Count > 0 AndAlso CanEditPlans
            .GSel1.gDelete.Enabled = dsBhvPlan.Tables(0).Rows.Count > 0 AndAlso CanDeletePlans
            .GSel1.gOK.Visible = False
            .GSel1.gCancel.Visible = False
        End With 'oBhvPlan

        BhvPlan_Enabler(False)

    End Sub 'ActionOn_g1Cancel_Click

    Friend Sub ActionOn_Gsel2_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBhvPlan
            .GSel2.gDelete.Visible = False
            .GSel2.gInsert.Visible = False
            .GSel2.gEdit.Visible = False
            .GSel2.gOK.Visible = True
            .GSel2.gCancel.Visible = True
            .GSel2.DataGrid.ReadOnly = False
            .GSel2.DataGrid.AllowNavigation = True
            .GSel2.DataGrid.Enabled = True
            Try
                .BindingContext(dsBtarget.Tables(0)).EndCurrentEdit()
                .BindingContext(dsBtarget.Tables(0)).Position = .BindingContext(dsBtarget.Tables(0)).Count - 1
                .BindingContext(dsBtarget.Tables(0)).AddNew()
                .BindingContext(dsBtarget.Tables(0)).Position = .BindingContext(dsBtarget.Tables(0)).Count - 1

                'Determine the type of each column in the dataset
                'and set it to the proper initial value
                '------------------------------------------------
                Dim NewRowDex As Integer = .BindingContext(dsBtarget.Tables(0)).Position
                ActionOnInitDataSet(dsBtarget, NewRowDex)

                
                .GSel2.DataGrid.CurrentRowIndex = .BindingContext(dsBtarget.Tables(0)).Count - 1
                .GSel2.DataGrid.Refresh()
                dsBtarget.Tables("BTarget").Rows(.GSel2.DataGrid.CurrentRowIndex)(dsBtarget.Tables(0).Columns.Count - 1) = GetaKey("BTargets")
                BTarget_Enabler(True)
            Catch ex As Exception
                'No action taken
            End Try
        End With 'oBhvPlan

    End Sub 'ActionOn_g2Insert_Click

    Friend Sub ActionOn_Gsel2_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBhvPlan
            dsBtarget.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex).BeginEdit()
            .GSel2.DataGrid.ReadOnly = False
            .GSel2.DataGrid.AllowNavigation = False
            .GSel2.DataGrid.Enabled = True
            .GSel2.DataGrid.Enabled = False
            .GSel2.gDelete.Visible = False
            .GSel2.gInsert.Visible = False
            .GSel2.gEdit.Visible = False
            .GSel2.gOK.Visible = True
            .GSel2.gCancel.Visible = True
        End With 'oBhvPlan

        BTarget_Enabler(True)

    End Sub 'ActionOn_g2Edit_Click

    Friend Sub ActionOn_Gsel2_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBhvPlan
            .BindingContext(dsBtarget.Tables(0)).RemoveAt(.GSel2.DataGrid.CurrentRowIndex)
            dsBtarget.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex).EndEdit()
            daBtarget.Update(dsBtarget.Tables(0))
            .GSel2.gInsert.Enabled = CanInsertTargets
            .GSel2.gEdit.Enabled = dsBtarget.Tables(0).Rows.Count > 0 AndAlso CanEditTargets
            .GSel2.gDelete.Enabled = dsBtarget.Tables(0).Rows.Count > 0 AndAlso CanDeleteTargets
        End With 'oBhvPlan

    End Sub 'ActionOn_g2Delete_Click

    Friend Sub ActionOn_Gsel2_OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBhvPlan
            dsBtarget.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex).EndEdit()
            daBtarget.Update(dsBtarget.Tables(0))
            .GSel2.gDelete.Visible = True
            .GSel2.gInsert.Visible = True
            .GSel2.gEdit.Visible = True
            .GSel2.gOK.Visible = False
            .GSel2.gCancel.Visible = False
            .GSel2.gInsert.Enabled = CanInsertTargets
            .GSel2.gEdit.Enabled = dsBtarget.Tables(0).Rows.Count > 0 AndAlso CanEditTargets
            .GSel2.gDelete.Enabled = dsBtarget.Tables(0).Rows.Count > 0 AndAlso CanDeleteTargets
        End With 'oBhvPlan

        BTarget_Enabler(False)

    End Sub 'ActionOn_g2OK_Click

    Friend Sub ActionOn_Gsel2_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBhvPlan
            .BindingContext(dsBtarget.Tables(0)).CancelCurrentEdit()
            dsBtarget.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex).RejectChanges()
            If inedit Then
                dsBtarget.Tables(0).Rows(.GSel2.DataGrid.CurrentRowIndex).CancelEdit()
            Else
                .BindingContext(dsBtarget.Tables(0)).RemoveAt(.GSel2.DataGrid.CurrentRowIndex)
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel2.DataGrid.DataSource, .GSel2.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel2.DataGrid.Refresh()
            .GSel2.gDelete.Visible = True
            .GSel2.gInsert.Visible = True
            .GSel2.gEdit.Visible = True
            .GSel2.gInsert.Enabled = CanInsertTargets
            .GSel2.gEdit.Enabled = dsBtarget.Tables(0).Rows.Count > 0 AndAlso CanEditTargets
            .GSel2.gDelete.Enabled = dsBtarget.Tables(0).Rows.Count > 0 AndAlso CanDeleteTargets
            .GSel2.gOK.Visible = False
            .GSel2.gCancel.Visible = False
        End With 'oBhvPlan
        BTarget_Enabler(False)

    End Sub 'ActionOn_g2Cancel_Click


    Friend Sub ActionOn_Gsel3_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBhvPlan
            .GSel3.gDelete.Visible = False
            .GSel3.gInsert.Visible = False
            .GSel3.gEdit.Visible = False
            .GSel3.gOK.Visible = True
            .GSel3.gCancel.Visible = True
            .GSel3.DataGrid.ReadOnly = False
            .GSel3.DataGrid.AllowNavigation = True
            .GSel3.DataGrid.Enabled = True
            Try
                .BindingContext(dsHypo.Tables(0)).EndCurrentEdit()
                .BindingContext(dsHypo.Tables(0)).Position = .BindingContext(dsHypo.Tables(0)).Count - 1
                .BindingContext(dsHypo.Tables(0)).AddNew()
                .BindingContext(dsHypo.Tables(0)).Position = .BindingContext(dsHypo.Tables(0)).Count - 1
                'Determine the type of each column in the dataset
                'and set it to the proper initial value
                '------------------------------------------------
                Dim NewRowDex As Integer = .BindingContext(dsHypo.Tables(0)).Position
                ActionOnInitDataSet(dsHypo, NewRowDex)

                .GSel3.DataGrid.CurrentRowIndex = .BindingContext(dsHypo.Tables(0)).Count - 1
                .GSel3.DataGrid.Refresh()
                dsHypo.Tables("hypo").Rows(.GSel3.DataGrid.CurrentRowIndex)(dsHypo.Tables(0).Columns.Count - 1) = GetaKey("hypothes")
                hypo_Enabler(True)
            Catch ex As Exception

            End Try
        End With 'oBhvPlan

    End Sub 'ActionOn_g3Insert_Click

    Friend Sub ActionOn_Gsel3_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBhvPlan
            dsHypo.Tables(0).Rows(.GSel3.DataGrid.CurrentRowIndex).BeginEdit()
            .GSel3.DataGrid.ReadOnly = False
            .GSel3.DataGrid.AllowNavigation = False
            .GSel3.DataGrid.Enabled = True
            .GSel3.DataGrid.Enabled = False
            .GSel3.gDelete.Visible = False
            .GSel3.gInsert.Visible = False
            .GSel3.gEdit.Visible = False
            .GSel3.gOK.Visible = True
            .GSel3.gCancel.Visible = True
        End With 'oBhvPlan

        hypo_Enabler(True)

    End Sub 'ActionOn_g3Edit_Click

    Friend Sub ActionOn_Gsel3_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBhvPlan
            .BindingContext(dsHypo.Tables(0)).RemoveAt(.GSel3.DataGrid.CurrentRowIndex)
            dsHypo.Tables(0).Rows(.GSel3.DataGrid.CurrentRowIndex).EndEdit()
            daHypo.Update(dsHypo.Tables(0))
            .GSel3.gInsert.Enabled = CanInsertHypos
            .GSel3.gEdit.Enabled = dsHypo.Tables(0).Rows.Count > 0 AndAlso CanEditHypos
            .GSel3.gDelete.Enabled = dsHypo.Tables(0).Rows.Count > 0 AndAlso CanDeleteHypos
        End With 'oBhvPlan

    End Sub 'ActionOn_g3Delete_Click

    Friend Sub ActionOn_Gsel3_OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBhvPlan
            dsHypo.Tables(0).Rows(.GSel3.DataGrid.CurrentRowIndex).EndEdit()
            daHypo.Update(dsHypo.Tables(0))
            .GSel3.gDelete.Visible = True
            .GSel3.gInsert.Visible = True
            .GSel3.gEdit.Visible = True
            .GSel3.gOK.Visible = False
            .GSel3.gCancel.Visible = False
            .GSel3.gInsert.Enabled = CanInsertHypos
            .GSel3.gEdit.Enabled = dsHypo.Tables(0).Rows.Count > 0 AndAlso CanEditHypos
            .GSel3.gDelete.Enabled = dsHypo.Tables(0).Rows.Count > 0 AndAlso CanDeleteHypos
        End With 'oBhvPlan

        hypo_Enabler(False)

    End Sub 'ActionOn_g3OK_Click

    Friend Sub ActionOn_Gsel3_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBhvPlan
            .BindingContext(dsHypo.Tables(0)).CancelCurrentEdit()
            dsHypo.Tables(0).Rows(.GSel3.DataGrid.CurrentRowIndex).RejectChanges()
            If inedit Then
                dsHypo.Tables(0).Rows(.GSel3.DataGrid.CurrentRowIndex).CancelEdit()
            Else
                .BindingContext(dsHypo.Tables(0)).RemoveAt(.GSel3.DataGrid.CurrentRowIndex)
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel3.DataGrid.DataSource, .GSel3.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel3.DataGrid.Refresh()
            .GSel3.gDelete.Visible = True
            .GSel3.gInsert.Visible = True
            .GSel3.gEdit.Visible = True
            .GSel3.gInsert.Enabled = CanInsertHypos
            .GSel3.gEdit.Enabled = dsHypo.Tables(0).Rows.Count > 0 AndAlso CanEditHypos
            .GSel3.gDelete.Enabled = dsHypo.Tables(0).Rows.Count > 0 AndAlso CanDeleteHypos
            .GSel3.gOK.Visible = False
            .GSel3.gCancel.Visible = False
        End With 'oBhvPlan

        hypo_Enabler(False)

    End Sub 'ActionOn_g3Cancel_Click

    Friend Sub ActionOn_Gsel4_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBhvPlan
            .GSel4.gDelete.Visible = False
            .GSel4.gInsert.Visible = False
            .GSel4.gEdit.Visible = False
            .GSel4.gOK.Visible = True
            .GSel4.gCancel.Visible = True
            .GSel4.DataGrid.ReadOnly = False
            .GSel4.DataGrid.AllowNavigation = True
            .GSel4.DataGrid.Enabled = True
            Try
                .BindingContext(dsReplace.Tables(0)).EndCurrentEdit()
                .BindingContext(dsReplace.Tables(0)).Position = .BindingContext(dsReplace.Tables(0)).Count - 1
                .BindingContext(dsReplace.Tables(0)).AddNew()
                .BindingContext(dsReplace.Tables(0)).Position = .BindingContext(dsReplace.Tables(0)).Count - 1
                'Determine the type of each column in the dataset
                'and set it to the proper initial value
                '------------------------------------------------
                Dim NewRowDex As Integer = .BindingContext(dsReplace.Tables(0)).Position
                ActionOnInitDataSet(dsReplace, NewRowDex)

                .GSel4.DataGrid.CurrentRowIndex = .BindingContext(dsReplace.Tables(0)).Count - 1
                .GSel4.DataGrid.Refresh()
                dsReplace.Tables("replace").Rows(.GSel4.DataGrid.CurrentRowIndex)(dsReplace.Tables(0).Columns.Count - 1) = _
                    GetaKey("breplaceplan")
                Replace_Enabler(True)
            Catch ex As Exception
                'No Action Taken
            End Try
        End With 'oBhvPlan

    End Sub 'ActionOn_g4Insert_Click

    Friend Sub ActionOn_Gsel4_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBhvPlan
            dsReplace.Tables(0).Rows(.GSel4.DataGrid.CurrentRowIndex).BeginEdit()
            .GSel4.DataGrid.ReadOnly = False
            .GSel4.DataGrid.AllowNavigation = False
            .GSel4.DataGrid.Enabled = True
            .GSel4.DataGrid.Enabled = False
            .GSel4.gDelete.Visible = False
            .GSel4.gInsert.Visible = False
            .GSel4.gEdit.Visible = False
            .GSel4.gOK.Visible = True
            .GSel4.gCancel.Visible = True
        End With 'oBhvPlan

        Replace_Enabler(True)

    End Sub 'ActionOn_g4Edit_Click

    Friend Sub ActionOn_Gsel4_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBhvPlan
            .BindingContext(dsReplace.Tables(0)).RemoveAt(.GSel4.DataGrid.CurrentRowIndex)
            dsReplace.Tables(0).Rows(.GSel4.DataGrid.CurrentRowIndex).EndEdit()
            daReplace.Update(dsReplace.Tables(0))
            .GSel4.gInsert.Enabled = CanInsertReplacements
            .GSel4.gEdit.Enabled = dsReplace.Tables(0).Rows.Count > 0 AndAlso CanEditReplacements
            .GSel4.gDelete.Enabled = dsReplace.Tables(0).Rows.Count > 0 AndAlso CanDeleteReplacements
        End With 'oBhvPlan

    End Sub 'ActionOn_g4Delete_Click

    Friend Sub ActionOn_Gsel4_OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBhvPlan
            dsReplace.Tables(0).Rows(.GSel4.DataGrid.CurrentRowIndex).EndEdit()
            daReplace.Update(dsReplace.Tables(0))
            .GSel4.gDelete.Visible = True
            .GSel4.gInsert.Visible = True
            .GSel4.gEdit.Visible = True
            .GSel4.gOK.Visible = False
            .GSel4.gCancel.Visible = False
            .GSel4.gInsert.Enabled = CanInsertReplacements
            .GSel4.gEdit.Enabled = dsReplace.Tables(0).Rows.Count > 0 AndAlso CanEditReplacements
            .GSel4.gDelete.Enabled = dsReplace.Tables(0).Rows.Count > 0 AndAlso CanDeleteReplacements
        End With 'oBhvPlan

        Replace_Enabler(False)

    End Sub 'ActionOn_g4OK_Click

    Friend Sub ActionOn_Gsel4_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBhvPlan
            .BindingContext(dsReplace.Tables(0)).CancelCurrentEdit()
            dsReplace.Tables(0).Rows(.GSel4.DataGrid.CurrentRowIndex).RejectChanges()
            If inedit Then
                dsReplace.Tables(0).Rows(.GSel4.DataGrid.CurrentRowIndex).CancelEdit()
            Else
                .BindingContext(dsReplace.Tables(0)).RemoveAt(.GSel4.DataGrid.CurrentRowIndex)
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel4.DataGrid.DataSource, .GSel4.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel4.DataGrid.Refresh()
            .GSel4.gDelete.Visible = True
            .GSel4.gInsert.Visible = True
            .GSel4.gEdit.Visible = True
            .GSel4.gInsert.Enabled = CanInsertReplacements
            .GSel4.gEdit.Enabled = dsReplace.Tables(0).Rows.Count > 0 AndAlso CanEditReplacements
            .GSel4.gDelete.Enabled = dsReplace.Tables(0).Rows.Count > 0 AndAlso CanDeleteReplacements
            .GSel4.gOK.Visible = False
            .GSel4.gCancel.Visible = False
        End With 'oBhvPlan

        Replace_Enabler(False)

    End Sub 'ActionOn_g4Cancel_Click

    Friend Sub ActionOn_Gsel5_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBhvPlan
            .GSel5.gDelete.Visible = False
            .GSel5.gInsert.Visible = False
            .GSel5.gEdit.Visible = False
            .GSel5.gOK.Visible = True
            .GSel5.gCancel.Visible = True
            .GSel5.DataGrid.ReadOnly = False
            .GSel5.DataGrid.AllowNavigation = True
            .GSel5.DataGrid.Enabled = True
            Try
                .BindingContext(dsPrevent.Tables(0)).EndCurrentEdit()
                .BindingContext(dsPrevent.Tables(0)).Position = .BindingContext(dsPrevent.Tables(0)).Count - 1
                .BindingContext(dsPrevent.Tables(0)).AddNew()
                .BindingContext(dsPrevent.Tables(0)).Position = .BindingContext(dsPrevent.Tables(0)).Count - 1
                'Determine the type of each column in the dataset
                'and set it to the proper initial value
                '------------------------------------------------
                Dim NewRowDex As Integer = .BindingContext(dsPrevent.Tables(0)).Position
                ActionOnInitDataSet(dsPrevent, NewRowDex)
                

                .GSel5.DataGrid.CurrentRowIndex = .BindingContext(dsPrevent.Tables(0)).Count - 1
                .GSel5.DataGrid.Refresh()
                dsPrevent.Tables("Prevent").Rows(.GSel5.DataGrid.CurrentRowIndex)(dsPrevent.Tables(0).Columns.Count - 1) = GetaKey("bpreventplan")
                Prevent_Enabler(True)
            Catch ex As Exception
                'No Action Taken
            End Try
        End With 'oBhvPlan

    End Sub 'ActionOn_g5Insert_Click

    Friend Sub ActionOn_Gsel5_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBhvPlan
            dsPrevent.Tables(0).Rows(.GSel5.DataGrid.CurrentRowIndex).BeginEdit()
            .GSel5.DataGrid.ReadOnly = False
            .GSel5.DataGrid.AllowNavigation = False
            .GSel5.DataGrid.Enabled = True
            .GSel5.DataGrid.Enabled = False
            .GSel5.gDelete.Visible = False
            .GSel5.gInsert.Visible = False
            .GSel5.gEdit.Visible = False
            .GSel5.gOK.Visible = True
            .GSel5.gCancel.Visible = True
        End With 'oBhvPlan

        Prevent_Enabler(True)

    End Sub 'ActionOn_g5Edit_Click

    Friend Sub ActionOn_Gsel5_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBhvPlan
            .BindingContext(dsPrevent.Tables(0)).RemoveAt(.GSel5.DataGrid.CurrentRowIndex)
            dsPrevent.Tables(0).Rows(.GSel5.DataGrid.CurrentRowIndex).EndEdit()
            daPrevent.Update(dsPrevent.Tables(0))
            .GSel5.gInsert.Enabled = CanInsertPreventives
            .GSel5.gEdit.Enabled = dsPrevent.Tables(0).Rows.Count > 0 AndAlso CanEditPreventives
            .GSel5.gDelete.Enabled = dsPrevent.Tables(0).Rows.Count > 0 AndAlso CanDeletePreventives
        End With 'oBhvPlan

    End Sub 'ActionOn_g5Delete_Click

    Friend Sub ActionOn_Gsel5_OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBhvPlan
            dsPrevent.Tables(0).Rows(.GSel5.DataGrid.CurrentRowIndex).EndEdit()
            daPrevent.Update(dsPrevent.Tables(0))
            .GSel5.gDelete.Visible = True
            .GSel5.gInsert.Visible = True
            .GSel5.gEdit.Visible = True
            .GSel5.gOK.Visible = False
            .GSel5.gCancel.Visible = False
            .GSel5.gInsert.Enabled = CanInsertPreventives
            .GSel5.gEdit.Enabled = dsPrevent.Tables(0).Rows.Count > 0 AndAlso CanEditPreventives
            .GSel5.gDelete.Enabled = dsPrevent.Tables(0).Rows.Count > 0 AndAlso CanDeletePreventives
        End With 'oBhvPlan

        Prevent_Enabler(False)

    End Sub 'ActionOn_g5OK_Click

    Friend Sub ActionOn_Gsel5_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBhvPlan
            .BindingContext(dsPrevent.Tables(0)).CancelCurrentEdit()
            dsPrevent.Tables(0).Rows(.GSel5.DataGrid.CurrentRowIndex).RejectChanges()
            If inedit Then
                dsPrevent.Tables(0).Rows(.GSel5.DataGrid.CurrentRowIndex).CancelEdit()
            Else
                .BindingContext(dsPrevent.Tables(0)).RemoveAt(.GSel5.DataGrid.CurrentRowIndex)
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel5.DataGrid.DataSource, .GSel5.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel5.DataGrid.Refresh()
            .GSel5.gDelete.Visible = True
            .GSel5.gInsert.Visible = True
            .GSel5.gEdit.Visible = True
            .GSel5.gInsert.Enabled = CanInsertPreventives
            .GSel5.gEdit.Enabled = dsPrevent.Tables(0).Rows.Count > 0 AndAlso CanEditPreventives
            .GSel5.gDelete.Enabled = dsPrevent.Tables(0).Rows.Count > 0 AndAlso CanDeletePreventives
            .GSel5.gOK.Visible = False
            .GSel5.gCancel.Visible = False
        End With 'oBhvPlan

        Prevent_Enabler(False)

    End Sub 'ActionOn_g5Cancel_Click

    Friend Sub ActionOn_Gsel6_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBhvPlan
            .GSel6.gDelete.Visible = False
            .GSel6.gInsert.Visible = False
            .GSel6.gEdit.Visible = False
            .GSel6.gOK.Visible = True
            .GSel6.gCancel.Visible = True
            .GSel6.DataGrid.ReadOnly = False
            .GSel6.DataGrid.AllowNavigation = True
            .GSel6.DataGrid.Enabled = True
            Try
                .BindingContext(dsResponse.Tables(0)).EndCurrentEdit()
                .BindingContext(dsResponse.Tables(0)).Position = .BindingContext(dsResponse.Tables(0)).Count - 1
                .BindingContext(dsResponse.Tables(0)).AddNew()
                .BindingContext(dsResponse.Tables(0)).Position = .BindingContext(dsResponse.Tables(0)).Count - 1
                'Determine the type of each column in the dataset
                'and set it to the proper initial value
                '------------------------------------------------
                Dim NewRowDex As Integer = .BindingContext(dsResponse.Tables(0)).Position
                ActionOnInitDataSet(dsResponse, NewRowDex)

                .GSel6.DataGrid.CurrentRowIndex = .BindingContext(dsResponse.Tables(0)).Count - 1
                .GSel6.DataGrid.Refresh()
                dsResponse.Tables("Response").Rows(.GSel6.DataGrid.CurrentRowIndex)(dsResponse.Tables(0).Columns.Count - 1) = GetaKey("bresponseplan")
                Response_Enabler(True)
            Catch ex As Exception
                'No Action Taken
            End Try
        End With 'oBhvPlan

    End Sub 'ActionOn_g6Insert_Click

    Friend Sub ActionOn_Gsel6_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBhvPlan
            dsResponse.Tables(0).Rows(.GSel6.DataGrid.CurrentRowIndex).BeginEdit()
            .GSel6.DataGrid.ReadOnly = False
            .GSel6.DataGrid.AllowNavigation = False
            .GSel6.DataGrid.Enabled = True
            .GSel6.DataGrid.Enabled = False
            .GSel6.gDelete.Visible = False
            .GSel6.gInsert.Visible = False
            .GSel6.gEdit.Visible = False
            .GSel6.gOK.Visible = True
            .GSel6.gCancel.Visible = True
        End With 'oBhvPlan

        Response_Enabler(True)

    End Sub 'ActionOn_g6Edit_Click

    Friend Sub ActionOn_Gsel6_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBhvPlan
            .BindingContext(dsResponse.Tables(0)).RemoveAt(.GSel6.DataGrid.CurrentRowIndex)
            dsResponse.Tables(0).Rows(.GSel6.DataGrid.CurrentRowIndex).EndEdit()
            daResponse.Update(dsResponse.Tables(0))
            .GSel6.gInsert.Enabled = CanInsertResponses
            .GSel6.gEdit.Enabled = dsResponse.Tables(0).Rows.Count > 0 AndAlso CanEditResponses
            .GSel6.gDelete.Enabled = dsResponse.Tables(0).Rows.Count > 0 AndAlso CanEditResponses
        End With 'oBhvPlan

    End Sub 'ActionOn_g6Delete_Click

    Friend Sub ActionOn_Gsel6_OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBhvPlan
            dsResponse.Tables(0).Rows(.GSel6.DataGrid.CurrentRowIndex).EndEdit()
            daResponse.Update(dsResponse.Tables(0))
            .GSel6.gDelete.Visible = True
            .GSel6.gInsert.Visible = True
            .GSel6.gEdit.Visible = True
            .GSel6.gOK.Visible = False
            .GSel6.gCancel.Visible = False
            .GSel6.gInsert.Enabled = CanInsertResponses
            .GSel6.gEdit.Enabled = dsResponse.Tables(0).Rows.Count > 0 AndAlso CanEditResponses
            .GSel6.gDelete.Enabled = dsResponse.Tables(0).Rows.Count > 0 AndAlso CanEditResponses
        End With 'oBhvPlan

        Response_Enabler(False)

    End Sub 'ActionOn_g6OK_Click

    Friend Sub ActionOn_Gsel6_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBhvPlan
            .BindingContext(dsResponse.Tables(0)).CancelCurrentEdit()
            dsResponse.Tables(0).Rows(.GSel6.DataGrid.CurrentRowIndex).RejectChanges()
            If inedit Then
                dsResponse.Tables(0).Rows(.GSel6.DataGrid.CurrentRowIndex).CancelEdit()
            Else
                .BindingContext(dsResponse.Tables(0)).RemoveAt(.GSel6.DataGrid.CurrentRowIndex)
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel6.DataGrid.DataSource, .GSel6.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel6.DataGrid.Refresh()
            .GSel6.gDelete.Visible = True
            .GSel6.gInsert.Visible = True
            .GSel6.gEdit.Visible = True
            .GSel6.gInsert.Enabled = CanInsertResponses
            .GSel6.gEdit.Enabled = dsResponse.Tables(0).Rows.Count > 0 AndAlso CanEditResponses
            .GSel6.gDelete.Enabled = dsResponse.Tables(0).Rows.Count > 0 AndAlso CanEditResponses
            .GSel6.gOK.Visible = False
            .GSel6.gCancel.Visible = False
        End With 'oBhvPlan

        Response_Enabler(False)

    End Sub 'ActionOn_g6Cancel_Click

    Friend Sub ActionOn_Gsel7_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBhvPlan
            .GSel7.gDelete.Visible = False
            .GSel7.gInsert.Visible = False
            .GSel7.gEdit.Visible = False
            .GSel7.gOK.Visible = True
            .GSel7.gCancel.Visible = True
            .GSel7.DataGrid.ReadOnly = False
            .GSel7.DataGrid.AllowNavigation = True
            .GSel7.DataGrid.Enabled = True
            Try
                .BindingContext(dsABCfactors.Tables(0)).EndCurrentEdit()
                .BindingContext(dsABCfactors.Tables(0)).Position = .BindingContext(dsABCfactors.Tables(0)).Count - 1
                .BindingContext(dsABCfactors.Tables(0)).AddNew()
                .BindingContext(dsABCfactors.Tables(0)).Position = .BindingContext(dsABCfactors.Tables(0)).Count - 1
                'Determine the type of each column in the dataset
                'and set it to the proper initial value
                '------------------------------------------------
                Dim NewRowDex As Integer = .BindingContext(dsABCfactors.Tables(0)).Position
                ActionOnInitDataSet(dsABCfactors, NewRowDex)

                .GSel7.DataGrid.CurrentRowIndex = .BindingContext(dsABCfactors.Tables(0)).Count - 1
                .GSel7.DataGrid.Refresh()
                dsABCfactors.Tables("ABCfactors").Rows(.GSel7.DataGrid.CurrentRowIndex)(dsABCfactors.Tables(0).Columns.Count - 1) = GetaKey("bwatch")
                ABCfactors_Enabler(True)
            Catch ex As Exception
                'No Action Taken
            End Try
        End With 'oBhvPlan

    End Sub 'ActionOn_g7Insert_Click

    Friend Sub ActionOn_Gsel7_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBhvPlan
            dsABCfactors.Tables(0).Rows(.GSel7.DataGrid.CurrentRowIndex).BeginEdit()
            .GSel7.DataGrid.ReadOnly = False
            .GSel7.DataGrid.AllowNavigation = False
            .GSel7.DataGrid.Enabled = True
            .GSel7.DataGrid.Enabled = False
            .GSel7.gDelete.Visible = False
            .GSel7.gInsert.Visible = False
            .GSel7.gEdit.Visible = False
            .GSel7.gOK.Visible = True
            .GSel7.gCancel.Visible = True
        End With 'oBhvPlan

        ABCfactors_Enabler(True)

    End Sub 'ActionOn_g7Edit_Click

    Friend Sub ActionOn_Gsel7_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBhvPlan
            .BindingContext(dsABCfactors.Tables(0)).RemoveAt(.GSel7.DataGrid.CurrentRowIndex)
            dsABCfactors.Tables(0).Rows(.GSel7.DataGrid.CurrentRowIndex).EndEdit()
            daABCfactors.Update(dsABCfactors.Tables(0))
            .GSel7.gInsert.Enabled = CanInsertABCs
            .GSel7.gEdit.Enabled = dsABCfactors.Tables(0).Rows.Count > 0 AndAlso CanEditABCs
            .GSel7.gDelete.Enabled = dsABCfactors.Tables(0).Rows.Count > 0 AndAlso CanDeleteABCs
        End With 'oBhvPlan

    End Sub 'ActionOn_g7Delete_Click

    Friend Sub ActionOn_Gsel7_OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBhvPlan
            dsABCfactors.Tables(0).Rows(.GSel7.DataGrid.CurrentRowIndex).EndEdit()
            daABCfactors.Update(dsABCfactors.Tables(0))
            .GSel7.gDelete.Visible = True
            .GSel7.gInsert.Visible = True
            .GSel7.gEdit.Visible = True
            .GSel7.gOK.Visible = False
            .GSel7.gCancel.Visible = False
            .GSel7.gInsert.Enabled = CanInsertABCs
            .GSel7.gEdit.Enabled = dsABCfactors.Tables(0).Rows.Count > 0 AndAlso CanEditABCs
            .GSel7.gDelete.Enabled = dsABCfactors.Tables(0).Rows.Count > 0 AndAlso CanDeleteABCs
        End With 'oBhvPlan

        ABCfactors_Enabler(False)

    End Sub 'ActionOn_g7OK_Click

    Friend Sub ActionOn_Gsel7_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBhvPlan
            .BindingContext(dsABCfactors.Tables(0)).CancelCurrentEdit()
            dsABCfactors.Tables(0).Rows(.GSel7.DataGrid.CurrentRowIndex).RejectChanges()
            If inedit Then
                dsABCfactors.Tables(0).Rows(.GSel7.DataGrid.CurrentRowIndex).CancelEdit()
            Else
                .BindingContext(dsABCfactors.Tables(0)).RemoveAt(.GSel7.DataGrid.CurrentRowIndex)
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel7.DataGrid.DataSource, .GSel7.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel7.DataGrid.Refresh()
            .GSel7.gDelete.Visible = True
            .GSel7.gInsert.Visible = True
            .GSel7.gEdit.Visible = True
            .GSel7.gInsert.Enabled = CanInsertABCs
            .GSel7.gEdit.Enabled = dsABCfactors.Tables(0).Rows.Count > 0 AndAlso CanEditABCs
            .GSel7.gDelete.Enabled = dsABCfactors.Tables(0).Rows.Count > 0 AndAlso CanDeleteABCs
            .GSel7.gOK.Visible = False
            .GSel7.gCancel.Visible = False
        End With 'oBhvPlan

        ABCfactors_Enabler(False)

    End Sub 'ActionOn_g7Cancel_Click

    Friend Sub ActionOn_Gsel8_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBhvPlan
            .GSel8.gDelete.Visible = False
            .GSel8.gInsert.Visible = False
            .GSel8.gEdit.Visible = False
            .GSel8.gOK.Visible = True
            .GSel8.gCancel.Visible = True
            .GSel8.DataGrid.ReadOnly = False
            .GSel8.DataGrid.AllowNavigation = True
            .GSel8.DataGrid.Enabled = True
            Try
                .BindingContext(dsOtherComp.Tables(0)).EndCurrentEdit()
                .BindingContext(dsOtherComp.Tables(0)).Position = .BindingContext(dsOtherComp.Tables(0)).Count - 1
                .BindingContext(dsOtherComp.Tables(0)).AddNew()
                .BindingContext(dsOtherComp.Tables(0)).Position = .BindingContext(dsOtherComp.Tables(0)).Count - 1
                'Determine the type of each column in the dataset
                'and set it to the proper initial value
                '------------------------------------------------
                Dim NewRowDex As Integer = .BindingContext(dsOtherComp.Tables(0)).Position
                ActionOnInitDataSet(dsOtherComp, NewRowDex)

                .GSel8.DataGrid.CurrentRowIndex = .BindingContext(dsOtherComp.Tables(0)).Count - 1
                .GSel8.DataGrid.Refresh()
                dsOtherComp.Tables("OtherComp").Rows(.GSel8.DataGrid.CurrentRowIndex)(dsOtherComp.Tables(0).Columns.Count - 1) = GetaKey("recommendations")
                OtherComp_Enabler(True)
            Catch ex As Exception
                'No Action Taken
            End Try
        End With 'oBhvPlan

    End Sub 'ActionOn_g8Insert_Click

    Friend Sub ActionOn_Gsel8_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBhvPlan
            dsOtherComp.Tables(0).Rows(.GSel8.DataGrid.CurrentRowIndex).BeginEdit()
            .GSel8.DataGrid.ReadOnly = False
            .GSel8.DataGrid.AllowNavigation = False
            .GSel8.DataGrid.Enabled = True
            .GSel8.DataGrid.Enabled = False
            .GSel8.gDelete.Visible = False
            .GSel8.gInsert.Visible = False
            .GSel8.gEdit.Visible = False
            .GSel8.gOK.Visible = True
            .GSel8.gCancel.Visible = True
        End With 'oBhvPlan

        OtherComp_Enabler(True)

    End Sub 'ActionOn_g8Edit_Click

    Friend Sub ActionOn_Gsel8_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBhvPlan
            .BindingContext(dsOtherComp.Tables(0)).RemoveAt(.GSel8.DataGrid.CurrentRowIndex)
            dsOtherComp.Tables(0).Rows(.GSel8.DataGrid.CurrentRowIndex).EndEdit()
            daOtherComp.Update(dsOtherComp.Tables(0))
            .GSel8.gInsert.Enabled = CanInsertOtherComps
            .GSel8.gEdit.Enabled = dsOtherComp.Tables(0).Rows.Count > 0 AndAlso CanEditOtherComps
            .GSel8.gDelete.Enabled = dsOtherComp.Tables(0).Rows.Count > 0 AndAlso CanDeleteOtherComps
        End With 'oBhvPlan

    End Sub 'ActionOn_g8Delete_Click

    Friend Sub ActionOn_Gsel8_OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBhvPlan
            dsOtherComp.Tables(0).Rows(.GSel8.DataGrid.CurrentRowIndex).EndEdit()
            daOtherComp.Update(dsOtherComp.Tables(0))
            .GSel8.gDelete.Visible = True
            .GSel8.gInsert.Visible = True
            .GSel8.gEdit.Visible = True
            .GSel8.gOK.Visible = False
            .GSel8.gCancel.Visible = False
            .GSel8.gInsert.Enabled = CanInsertOtherComps
            .GSel8.gEdit.Enabled = dsOtherComp.Tables(0).Rows.Count > 0 AndAlso CanEditOtherComps
            .GSel8.gDelete.Enabled = dsOtherComp.Tables(0).Rows.Count > 0 AndAlso CanDeleteOtherComps
        End With 'oBhvPlan

        OtherComp_Enabler(False)
        'recommendations
    End Sub 'ActionOn_g8OK_Click

    Friend Sub ActionOn_Gsel8_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBhvPlan
            .BindingContext(dsOtherComp.Tables(0)).CancelCurrentEdit()
            dsOtherComp.Tables(0).Rows(.GSel8.DataGrid.CurrentRowIndex).RejectChanges()
            If inedit Then
                dsOtherComp.Tables(0).Rows(.GSel8.DataGrid.CurrentRowIndex).CancelEdit()
            Else
                .BindingContext(dsOtherComp.Tables(0)).RemoveAt(.GSel8.DataGrid.CurrentRowIndex)
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel8.DataGrid.DataSource, .GSel8.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel8.DataGrid.Refresh()
            .GSel8.gDelete.Visible = True
            .GSel8.gInsert.Visible = True
            .GSel8.gEdit.Visible = True
            .GSel8.gInsert.Enabled = CanInsertOtherComps
            .GSel8.gEdit.Enabled = dsOtherComp.Tables(0).Rows.Count > 0 AndAlso CanEditOtherComps
            .GSel8.gDelete.Enabled = dsOtherComp.Tables(0).Rows.Count > 0 AndAlso CanDeleteOtherComps
            .GSel8.gOK.Visible = False
            .GSel8.gCancel.Visible = False
        End With 'oBhvPlan

        OtherComp_Enabler(False)

    End Sub 'ActionOn_g8Cancel_Click
    Private Sub BhvPlan_Enabler(ByRef param As Boolean)

        With oBhvPlan
            .Check1.Enabled = param
            .ComboBox1.Enabled = param
            .DateTimePicker1.Enabled = param
            .ComboBox2.Enabled = param
            .hdsEditBox1.ReadOnly = Not param
            .hdsEditBox2.ReadOnly = Not param
            .hdsEditBox3.ReadOnly = Not param
            If param Then
                .hdsEditBox1.BackColor = ActiveBackColor
                .hdsEditBox1.ForeColor = ActiveForeColor
                .hdsEditBox2.BackColor = ActiveBackColor
                .hdsEditBox2.ForeColor = ActiveForeColor
                .hdsEditBox3.BackColor = ActiveBackColor
                .hdsEditBox3.ForeColor = ActiveForeColor
            Else
                .hdsEditBox1.BackColor = DisabledBackColor
                .hdsEditBox1.ForeColor = DisabledForeColor
                .hdsEditBox2.BackColor = DisabledBackColor
                .hdsEditBox2.ForeColor = DisabledForeColor
                .hdsEditBox3.BackColor = DisabledBackColor
                .hdsEditBox3.ForeColor = DisabledForeColor
            End If
        End With 'oBhvPlan

    End Sub
    Private Sub BTarget_Enabler(ByRef param As Boolean)

        With oBhvPlan
            .NumericUpDown1.Enabled = param
            .NumericUpDown2.Enabled = param
            .Combo1.Enabled = param
            .Combo2.Enabled = param
            .TextBox1.ReadOnly = Not param
            If param Then
                .TextBox1.BackColor = ActiveBackColor
                .TextBox1.ForeColor = ActiveForeColor
            Else
                .TextBox1.BackColor = DisabledBackColor
                .TextBox1.ForeColor = DisabledForeColor
            End If
        End With 'oBhvPlan

    End Sub
    Private Sub hypo_Enabler(ByRef param As Boolean)

        With oBhvPlan
            '.NumericUpDown1.Enabled = param
            '.NumericUpDown2.Enabled = param
            '.Combo1.Enabled = param
            '.Combo2.Enabled = param
            '.TextBox1.ReadOnly = Not param
            'If param Then
            '    .TextBox1.BackColor = ActiveBackColor
            '    .TextBox1.ForeColor = ActiveForeColor
            'Else
            '    .TextBox1.BackColor = DisabledBackColor
            '    .TextBox1.ForeColor = DisabledForeColor
            'End If
        End With 'oBhvPlan

    End Sub
    Private Sub Replace_Enabler(ByRef param As Boolean)

        With oBhvPlan
            .TextBox2.ReadOnly = Not param
            If param Then
                .TextBox2.BackColor = ActiveBackColor
                .TextBox2.ForeColor = ActiveForeColor
            Else
                .TextBox2.BackColor = DisabledBackColor
                .TextBox2.ForeColor = DisabledForeColor
            End If
        End With 'oBhvPlan

    End Sub
    Private Sub Prevent_Enabler(ByRef param As Boolean)

        With oBhvPlan
            .TextBox5.ReadOnly = Not param
            If param Then
                .TextBox5.BackColor = ActiveBackColor
                .TextBox5.ForeColor = ActiveForeColor
            Else
                .TextBox5.BackColor = DisabledBackColor
                .TextBox5.ForeColor = DisabledForeColor
            End If
        End With 'oBhvPlan

    End Sub
    Private Sub Response_Enabler(ByRef param As Boolean)

        With oBhvPlan
            .TextBox6.ReadOnly = Not param
            If param Then
                .TextBox6.BackColor = ActiveBackColor
                .TextBox6.ForeColor = ActiveForeColor
            Else
                .TextBox6.BackColor = DisabledBackColor
                .TextBox6.ForeColor = DisabledForeColor
            End If
        End With 'oBhvPlan

    End Sub
    Private Sub ABCfactors_Enabler(ByRef param As Boolean)

        With oBhvPlan
            .TextBox7.ReadOnly = Not param
            If param Then
                .TextBox7.BackColor = ActiveBackColor
                .TextBox7.ForeColor = ActiveForeColor
            Else
                .TextBox7.BackColor = DisabledBackColor
                .TextBox7.ForeColor = DisabledForeColor
            End If
        End With 'oBhvPlan

    End Sub
    Private Sub OtherComp_Enabler(ByRef param As Boolean)

        With oBhvPlan
            .TextBox8.ReadOnly = Not param
            .TextBox9.ReadOnly = Not param
            .TextBox10.ReadOnly = Not param
            .TextBox11.ReadOnly = Not param
            If param Then
                .TextBox8.BackColor = ActiveBackColor
                .TextBox8.ForeColor = ActiveForeColor
                .TextBox9.BackColor = ActiveBackColor
                .TextBox9.ForeColor = ActiveForeColor
                .TextBox10.BackColor = ActiveBackColor
                .TextBox10.ForeColor = ActiveForeColor
                .TextBox11.BackColor = ActiveBackColor
                .TextBox11.ForeColor = ActiveForeColor
            Else
                .TextBox8.BackColor = DisabledBackColor
                .TextBox8.ForeColor = DisabledForeColor
                .TextBox9.BackColor = DisabledBackColor
                .TextBox9.ForeColor = DisabledForeColor
                .TextBox10.BackColor = DisabledBackColor
                .TextBox10.ForeColor = DisabledForeColor
                .TextBox11.BackColor = DisabledBackColor
                .TextBox11.ForeColor = DisabledForeColor
            End If
        End With 'oBhvPlan

    End Sub
    Private Sub SetRights()
        'Public CanInsertPlans, CanEditPlans, CanDeletePlans As Boolean
        CanInsertPlans = permitted("bhvPlans", "Insert")
        CanEditPlans = permitted("bhvPlans", "Update")
        CanDeletePlans = permitted("bhvPlans", "Delete")
        'Public CanInsertTargets, CanEditTargets, CanDeleteTargets As Boolean
        CanInsertTargets = permitted("btargets", "Insert")
        CanEditTargets = permitted("btargets", "Update")
        CanDeleteTargets = permitted("btargets", "Delete")
        'Public CanInsertHypos, CanEditHypos, CanDeleteHypos As Boolean
        CanInsertHypos = permitted("hypothes", "Insert")
        CanEditHypos = permitted("hypothes", "Update")
        CanDeleteHypos = permitted("hypothes", "Delete")
        'Public CanInsertReplacements, CanEditReplacements, CanDeleteReplacements As Boolean
        CanInsertReplacements = permitted("breplaceplan", "Insert")
        CanEditReplacements = permitted("breplaceplan", "Update")
        CanDeleteReplacements = permitted("breplaceplan", "Delete")
        'Public CanInsertPreventives, CanEditPreventives, CanDeletePreventives As Boolean
        CanInsertPreventives = permitted("bPreventplan", "Insert")
        CanEditPreventives = permitted("bPreventplan", "Update")
        CanDeletePreventives = permitted("bPreventplan", "Delete")
        'Public CanInsertResponses, CanEditResponses, CanDeleteResponses As Boolean
        CanInsertResponses = permitted("bresponseplan", "Insert")
        CanEditResponses = permitted("bresponseplan", "Update")
        CanDeleteResponses = permitted("bresponseplan", "Delete")
        'Public CanInsertABCs, CanEditABCs, CanDeleteABCs As Boolean
        CanInsertABCs = permitted("bwatch", "Insert")
        CanEditABCs = permitted("bwatch", "Update")
        CanDeleteABCs = permitted("bwatch", "Delete")
        'Public CanInsertOtherComps, CanEditOtherComps, CanDeleteOtherComps As Boolean
        CanInsertOtherComps = permitted("recommendations", "Insert")
        CanEditOtherComps = permitted("recommendations", "Update")
        CanDeleteOtherComps = permitted("recommendations", "Delete")

    End Sub

    Friend Sub ActionOn_hdsEditBox1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oBhvPlan
            TextToCheck = .hdsEditBox1.Text
            ControlBeingChecked = .hdsEditBox1
            .btnSpellChkr.Enabled = True
        End With 'oBhvPlan

    End Sub 'ActionON_hdsEditBox1_GotFocus

    Friend Sub ActionOn_hdsEditBox2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oBhvPlan
            TextToCheck = .hdsEditBox2.Text
            ControlBeingChecked = .hdsEditBox2
            .btnSpellChkr.Enabled = True
        End With 'oBhvPlan

    End Sub 'ActionOn_hdsEditBox2_GotFocus

    Friend Sub ActionOn_hdsEditBox3_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oBhvPlan
            TextToCheck = .hdsEditBox3.Text
            ControlBeingChecked = .hdsEditBox3
            .btnSpellChkr.Enabled = True
        End With 'oBhvPlan

    End Sub 'ActionOn_hdsEditBox3_GotFocus

    Friend Sub ActionOn_TextBox1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oBhvPlan
            TextToCheck = .TextBox1.Text
            ControlBeingChecked = .TextBox1
            .btnSpellChkr.Enabled = True
        End With 'oBhvPlan

    End Sub 'ActionOnTextBox1_GotFocus

    Friend Sub ActionOn_TextBox2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oBhvPlan
            TextToCheck = .TextBox2.Text
            ControlBeingChecked = .TextBox2
            .btnSpellChkr.Enabled = True
        End With 'oBhvPlan

    End Sub 'ActionOnTextBox2_GotFocus

    Friend Sub ActionOn_TextBox5_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oBhvPlan
            TextToCheck = .TextBox5.Text
            ControlBeingChecked = .TextBox5
            .btnSpellChkr.Enabled = True
        End With 'oBhvPlan

    End Sub 'ActionOnTextBox5_GotFocus

    Friend Sub ActionOn_TextBox6_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oBhvPlan
            TextToCheck = .TextBox6.Text
            ControlBeingChecked = .TextBox6
            .btnSpellChkr.Enabled = True
        End With 'oBhvPlan

    End Sub 'ActionOnTextBox6_GotFocus

    Friend Sub ActionOn_TextBox7_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oBhvPlan
            TextToCheck = .TextBox7.Text
            ControlBeingChecked = .TextBox7
            .btnSpellChkr.Enabled = True
        End With 'oBhvPlan

    End Sub 'ActionOnTextBox7_GotFocus

    Friend Sub ActionOn_TextBox11_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oBhvPlan
            TextToCheck = .TextBox11.Text
            ControlBeingChecked = .TextBox11
            .btnSpellChkr.Enabled = True
        End With 'oBhvPlan

    End Sub 'ActionOnTextBox11_GotFocus

    Friend Sub ActionOn_TextBox10_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oBhvPlan
            TextToCheck = .TextBox10.Text
            ControlBeingChecked = .TextBox10
            .btnSpellChkr.Enabled = True
        End With 'oBhvPlan

    End Sub 'ActionOnTextBox10_GotFocus

    Friend Sub ActionOn_TextBox8_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oBhvPlan
            TextToCheck = .TextBox8.Text
            ControlBeingChecked = .TextBox8
            .btnSpellChkr.Enabled = True
        End With 'oBhvPlan

    End Sub 'ActionOnTextBox8_GotFocus

    Friend Sub ActionOn_TextBox9_TextChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oBhvPlan
            TextToCheck = .TextBox9.Text
            ControlBeingChecked = .TextBox9
            .btnSpellChkr.Enabled = True
        End With 'oBhvPlan

    End Sub 'ActionOnTextBox9_TextChanged

End Class
