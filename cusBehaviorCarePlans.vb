Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection
Public Class cusBehaviorCarePlans

    Friend WithEvents oMainForm As PPSDotNet.Form1
    Private oCarePlans As cntCarePlans

    'Data Adapters
    Friend daStuff As New OdbcDataAdapter
    Friend daCarePlans As New OdbcDataAdapter

    'Data Sets
    Friend dsStuff As New DataSet
    Friend dsCarePlans As New DataSet

    'Connections
    Private StuffConnection As New OdbcConnection(strconn)
    Private CarePlansConnection As New OdbcConnection(strconn)

    'ODBC Commands
    Private StuffCmd As OdbcCommand
    Private CarePlansCmd As OdbcCommand

    'ODBC Transactions
    Private StuffTrans As OdbcTransaction
    Private CarePlansTrans As OdbcTransaction

    'Transaction Flags
    Private InterventionsTransCommitted As Boolean
    Private ComponentsTransCommitted As Boolean
    Private CarePlansTransCommitted As Boolean
    Private ICD9TransCommitted As Boolean
    Private PlanItemsTransCommitted As Boolean


    Friend Structure struLObjNo
        Friend ObjNo As String
        Friend ObjKey As Integer
    End Structure
    Friend Structure struLCond
        Friend Condition As String
        Friend ConditionType As String
        Friend CarePlanKey As Integer
        Friend ConditionKey As Integer
    End Structure
    Friend Structure struLDisease
        Friend Title As String
        Friend Type As String
        Friend Icd9Key As Integer
        Friend CarePlanKey As Integer
        Friend CPDiseaseKey As Integer
    End Structure
    Friend Structure struLInterv
        Friend IntervType As String
        Friend shortdesc As String
        Friend linktype As String
        Friend intervention As String
        Friend intervention_code As Integer
        Friend intervention_desc As String
        Friend trainobj_linkkey As Integer
        Friend so_instruct As String
        Friend so_notes As String
        Friend so_cyclemon As Integer
        Friend so_cycleday As Integer
        Friend signoff_cyclemon As Integer
        Friend signoff_cycleday As Integer
        Friend so_title As String
        Friend so_resp_key As Integer
        Friend so_discipline As String
        Friend so_singoff As Integer
        Friend medication As String
        Friend dosage As String
        Friend route As String
        Friend frequency As String
        Friend psychotrop As Boolean
        Friend antidepress As Boolean
        Friend seffects As String
        Friend rx_notes As String
        Friend devicetype As String
        Friend domainn As String
        Friend namenumber As String
        Friend replaclife As String
        Friend mainttype As String
        Friend maintsched As String
        Friend how2get1 As String
        Friend careplan_key As Integer
        Friend ninterv_key As Integer
        Friend careplaninterv_key As Integer
        Friend obj_key As Integer
        Friend objno As String
    End Structure
    Friend Structure struLPlanning
        Friend Need As String
        Friend Goal As String
        Friend CarePlanKey As Integer
        Friend NCPPkey As Integer
    End Structure
    Friend Structure struConditions
        Friend Condition As String
        Friend CondType As String
        Friend CarePlanLibKey As Integer
        Friend ConditionKey As Integer
        Friend LibCondLinkKey As Integer
    End Structure
    Friend Structure struICD9
        Friend Title As String
        Friend Type As String
        Friend ICD9key As Integer
        Friend CarePlanLibKey As Integer
        Friend LibICD9LinkKey As Integer
    End Structure
    Friend Structure struInterv
        Friend intervtype As String
        Friend shortdesc As String
        Friend linktype As String
        Friend intervention As String
        Friend intervention_code As Integer
        Friend intervention_desc As String
        Friend trainobj_linkkey As String
        Friend so_instruct As String
        Friend so_notes As String
        Friend so_cyclemon As Integer
        Friend so_cycleday As Integer
        Friend signoff_cyclemon As Integer
        Friend signoff_cycleday As Integer
        Friend so_title As String
        Friend so_resp_key As Integer
        Friend so_discipline As String
        Friend so_signoff As Integer
        Friend medication As String
        Friend dosage As String
        Friend route As String
        Friend frequency As String
        Friend psychotrop As Boolean
        Friend antidepress As Boolean
        Friend seffects As String
        Friend rx_notes As String
        Friend devicetype As String
        Friend domainn As String
        Friend namenumber As String
        Friend replaclife As String
        Friend mainttype As String
        Friend maintsched As String
        Friend how2get1 As String
        Friend careplanlibkey As Integer
        Friend NurseInterv_key As Integer
        Friend libnintervlink_key As Integer
        Friend objkey As Integer
    End Structure
    Friend Structure struPlanning
        Friend Need As String
        Friend Goal As String
        Friend CarePlanLibKey As Integer
        Friend NCCPkey As Integer
        Friend LibNPlanLinkKey As Integer
    End Structure


    Friend FreeHand As Boolean
    Friend StuffConnectionOpen As Boolean
    Private CanInsertInterventions As Boolean
    Private CanEditInterventions As Boolean
    Private CanDeleteInterventions As Boolean
    Private CanInsertCarePlans As Boolean
    Private CanEditCarePlans As Boolean
    Private CanDeleteCarePlans As Boolean
    Private CanInsertICD9 As Boolean
    Private CanEditICD9 As Boolean
    Private CanDeleteICD9 As Boolean
    Private CanInsertComponents As Boolean
    Private CanEditComponents As Boolean
    Private CanDeleteComponents As Boolean
    Private CanInsertPlanItems As Boolean
    Private CanEditPlanItems As Boolean
    Private CanDeletePlanItems As Boolean
    Friend InLoad As Boolean = True
    Friend InEdit As Boolean = False
    Friend Canceling As Boolean = False
    Friend AllStaffTable As New DataTable
    Friend InInit As Boolean

    Friend AllServObj(0) As struLObjNo
    Friend LinkedConditions(0) As struLCond
    Friend LinkedDiseases(0) As struLDisease
    Friend LinkedInterventions(0) As struLInterv
    Friend LinkedPlanningItems(0) As struLPlanning
    Friend ConditionsRay(0) As struConditions
    Friend DiseaseRay(0) As struICD9
    Friend InterventionRay(0) As struInterv
    Friend PlanningItemsRay(0) As struPlanning
    Friend CPSelectedInterv(0) As Boolean
    Friend CPObjNo(0) As String
    Friend CPObjKeys(0) As Integer

    Friend ShowObjDelMsg As Boolean
    'Friend HasInsert, HasEdit, HasDelete, 
    Private CalledFromInsert As Boolean
    Friend CarePlanPage As String

    Private nCurrentCli As Integer = -9

    Friend Sub ActionOnCarePlans_Load(ByRef oCtrl As cntCarePlans, ByRef oForm As PPSDotNet.Form1, ByVal strPage As String)

        oCarePlans = oCtrl
        oMainForm = oForm
        CarePlanPage = strPage

        If openclikey <> nCurrentCli Then
            If nCurrentCli = -9 Then
                ' Bind the various container controls 
                ' to procedures of this class
                '------------------------------------
                PerformLogicBindings()

                LoadMiscStuff()
                LoadNCPdata()
                LoadComponents()
                FormatContainer()

            Else
                LoadMiscStuff()
                LoadNCPdata()
                LoadComponents()
            End If
        Else
            StartCarePlansTransaction()
        End If


    End Sub 'ActionOnCarePlans_Load

    Private Sub FormatContainer()

        With oCarePlans
            .Visible = False
            .Text = ReferToCP + " for " + openfirst
            .TabPage1.Text = ReferToCP
            .Label12.Text = .Label12.Text + " " + openfirst
            .Label14.Text = .Label14.Text + " " + openfirst
            .Label17.Text = .Label17.Text + " " + openfirst
            .Label17.Text = .Label17.Text + " " + openfirst
            StuffConnectionOpen = False

            AllStaffTable.Columns.Add("StaffName")
            AllStaffTable.Columns.Add("StaffKey")
            Dim r As Integer
            For r = 0 To allStaff.GetUpperBound(0)
                AllStaffTable.Rows.Add(New Object() {allStaff(r).StaffName, allStaff(r).StaffKey})
            Next
            .Combo1.DataSource = AllStaffTable
            .Combo1.DisplayMember = "StaffName"
            .Combo1.ValueMember = "StaffKey"

            CarePlansTransCommitted = True
            FreeHand = False

            CanInsertCarePlans = permitted("careplan", "Insert")
            CanEditCarePlans = permitted("careplan", "Update")
            CanDeleteCarePlans = permitted("careplan", "Delete")

            ' 0. careplanname, 
            ' 1. StartDate, 
            ' 2. enddate, 
            ' 3. is_current, 
            ' 4. memo, 
            ' 5. diagnosis, 
            ' 6. subjectivedata, 
            ' 7. objectivedata, 
            ' 8. etiology, 
            ' 9. evaluation, 
            '10. completeddate, 
            '11. dsm4_key, 
            '12. staff_key, 
            '13. client_key, 
            '14. careplanlib_key, 
            '15. careplan_key
            .Gsel1.DataGrid.DataSource = dsCarePlans
            .GSel1.DataGrid.DataMember = "careplan"

            FormatGsel("careplan", .GSel1)

            Dim TableStyle As New DataGridTableStyle
            TableStyle.MappingName = "careplan"
            With TableStyle.GridColumnStyles
                TableStyle.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(0)
                    '.HeaderText = refertocp
                    .HeaderText = "Care Plan"
                    .MappingName = "careplanname"
                    .Width = 0.97 * oCarePlans.Gsel1.DataGrid.Width
                    .NullText = String.Empty
                End With
                TableStyle.GridColumnStyles.Add(New DataGridTextBoxColumn)
                oCarePlans.Gsel1.DataGrid.TableStyles.Add(TableStyle)
            End With
            .Gsel1.DataGrid.CaptionVisible = False
            .GSel1.gEdit.Enabled = CanEditCarePlans 'And HasEdit
            .GSel1.gInsert.Enabled = CanInsertCarePlans 'And HasInsert
            .Gsel1.gDelete.Enabled = CanDeleteCarePlans
            .GSel1.gOK.Visible = False
            .Gsel1.gCancel.Visible = False
            .GSel1.DataGrid.ReadOnly = True
            .GSel1.DataGrid.AllowNavigation = True

            ' 0. careplanname, 
            .StartDate.DataBindings.Add("Value", dsCarePlans, "CarePlan.startdate") ' 1. StartDate, 
            .EndDate.DataBindings.Add("Value", dsCarePlans, "CarePlan.enddate") ' 2. enddate, 
            ' 3. is_current, 
            .Edit6.DataBindings.Add("Text", dsCarePlans, "CarePlan.memo") ' 4. memo, 
            .Edit4.DataBindings.Add("Text", dsCarePlans, "CarePlan.diagnosis") ' 5. diagnosis, 
            .Edit1.DataBindings.Add("Text", dsCarePlans, "CarePlan.subjectivedata") ' 6. subjectivedata, 
            .Edit2.DataBindings.Add("Text", dsCarePlans, "CarePlan.diagnosis") ' 7. objectivedata, 
            .Edit3.DataBindings.Add("Text", dsCarePlans, "CarePlan.diagnosis") ' 8. etiology, 
            .Edit5.DataBindings.Add("Text", dsCarePlans, "CarePlan.diagnosis") ' 9. evaluation, 
            .CompDate.DataBindings.Add("Value", dsCarePlans, "CarePlan.completeddate") '10. completeddate, 
            '11. dsm4_key, 
            '.Combo1.DataBindings.Add("Value", dsCarePlans, "CarePlan.staff_key") '12. staff_key, 
            '13. client_key, 
            '14. careplanlib_key, 
            '15. careplan_key

            If CarePlanPage = "add" Then
                Dim sender As System.Object
                Dim e As System.EventArgs
                ActionOn_Gsel1_Insert_Click(sender, e)
            Else
                Dim kounter As Integer
                For kounter = 0 To dsCarePlans.Tables(0).Rows.Count - 1
                    If dsCarePlans.Tables(0).Rows(kounter)(0).ToString = CarePlanPage.Trim Then
                        .BindingContext(dsCarePlans.Tables("careplan")).Position = kounter
                        Exit For
                    End If
                Next
            End If
            'If openncpkey = -1 And helpvect = "ADDNCP" Then
            '    Thisform.gsel1.binsert.Click()
            'Else
            '    si = Ascan(Thisform.gsel1.dataray, openncpkey, 1, 0, 16, 8)
            '    Thisform.gsel1.List.ListIndex = si
            '    Thisform.gsel1.List.InteractiveChange()
            'End If
            If dsCarePlans.Tables(0).Rows.Count > 0 Then
                Dim I As Integer
                For I = 0 To allStaff.GetUpperBound(0)
                    If dsCarePlans.Tables(0).Rows(0)(12) = allStaff(I).StaffKey Then
                        .Combo1.SelectedIndex = I
                        .Combo1.Text = allStaff(I).StaffName
                        Exit For
                    End If
                Next
            End If
            Enabler(False)
            .Visible = True
        End With 'oCarePlans

    End Sub

    Private Sub LoadComponents()
        If Not StuffConnectionOpen Then
            GetStuffConnection()
            StuffConnectionOpen = True
        Else
            dsStuff.Clear()
        End If
        Dim CurCarePlanKey, CurCarePlanLibKey As Integer

        With oCarePlans
            If dsCarePlans.Tables(0).Rows.Count > 0 Then 'thisform.gsel1.rowcount > 0 Then
                CurCarePlanKey = dsCarePlans.Tables(0).Rows(IIf(.Gsel1.DataGrid.CurrentRowIndex >= 0, .Gsel1.DataGrid.CurrentRowIndex, 0))(15) 'thisform.gsel1.dataray[max(1,thisform.gsel1.list.ListIndex),16]
                CurCarePlanLibKey = dsCarePlans.Tables(0).Rows(IIf(.Gsel1.DataGrid.CurrentRowIndex >= 0, .Gsel1.DataGrid.CurrentRowIndex, 0))(14) 'thisform.gsel1.dataray[max(1,thisform.gsel1.list.ListIndex),15]
                '!'
                '!' Load linked conditions - Those conditions linked to this particular care plan (a person's care plan)
                '!'
                Dim tq As String = "select condition, condtype, careplan_key, condition_key from careplanconditions where careplan_key=" + CurCarePlanKey.ToString.Trim + " order by condition"
                Try
                    StuffCmd.CommandText = tq
                    daStuff.SelectCommand = StuffCmd
                    daStuff.Fill(dsStuff, "lconds")
                Catch ex As Exception
                    MsgBox("Error: Unable to access careplanconditions table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select careplanconditions")
                End Try
                If dsStuff.Tables("lconds").Rows.Count > 0 Then
                    ReDim LinkedConditions(dsStuff.Tables("lconds").Rows.Count - 1)
                    Dim z As Integer = 0
                    Dim TableRow As DataRow
                    For Each TableRow In dsStuff.Tables("lconds").Rows
                        LinkedConditions(z).Condition = TableRow("condition")
                        LinkedConditions(z).ConditionType = TableRow("condtype")
                        LinkedConditions(z).CarePlanKey = TableRow("careplan_key")
                        LinkedConditions(z).ConditionKey = TableRow("condition_key")
                        z = z + 1
                    Next
                Else
                    ReDim LinkedConditions(0)
                    LinkedConditions(0).Condition = ""
                    LinkedConditions(0).ConditionType = ""
                    LinkedConditions(0).CarePlanKey = -9
                    LinkedConditions(0).ConditionKey = -9
                End If

                '!'
                '!' Load the Disease array
                '!'
                tq = "select title, type, icd9_key, careplan_key, cpdisease_key from careplandiseases where careplan_key = " + CurCarePlanKey.ToString.Trim + " order by title"
                Try
                    StuffCmd.CommandText = tq
                    daStuff.SelectCommand = StuffCmd
                    daStuff.Fill(dsStuff, "ldisease")
                Catch ex As Exception
                    MsgBox("Error: Unable to access careplandiseases table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select careplandiseases")
                End Try
                If dsStuff.Tables("ldisease").Rows.Count > 0 Then
                    ReDim LinkedDiseases(dsStuff.Tables("ldisease").Rows.Count - 1)
                    Dim z As Integer = 0
                    Dim TableRow As DataRow
                    For Each TableRow In dsStuff.Tables("ldisease").Rows
                        LinkedDiseases(z).Title = TableRow("title")
                        LinkedDiseases(z).Type = TableRow("type")
                        LinkedDiseases(z).Icd9Key = TableRow("icd9_key")
                        LinkedDiseases(z).CarePlanKey = TableRow("careplan_key")
                        LinkedDiseases(z).CPDiseaseKey = TableRow("cpdisease_key")
                        z = z + 1
                    Next
                Else
                    ReDim LinkedDiseases(0)
                    LinkedDiseases(0).Title = ""
                    LinkedDiseases(0).Type = ""
                    LinkedDiseases(0).Icd9Key = -9
                    LinkedDiseases(0).CarePlanKey = -9
                    LinkedDiseases(0).CPDiseaseKey = -9
                End If
                '!'
                '!' Load Interventions array
                '!'
                tq = " Select intervtype, shortdesc,intervention,intervention_code,intervention_desc,linktype,trainobj_linkkey,so_instruct,so_notes,so_cyclemon,so_cycleday,signoff_cyclemon,signoff_cycleday,so_title,so_resp_key,so_discipline,so_singoff,medication,dosage,route,frequency,psychotrop,antidepress,seffects,rx_notes,devicetype,domainn,namenumber,replaclife,mainttype,maintsched,how2get1,careplan_key,ninterv_key,careplaninterv_key,obj_key from careplaninterventions where careplan_key = " + CurCarePlanKey.ToString.Trim + " order by shortdesc"
                Try
                    StuffCmd.CommandText = tq
                    daStuff.SelectCommand = StuffCmd
                    daStuff.Fill(dsStuff, "linterv")
                Catch ex As Exception
                    MsgBox("Error: Unable to access careplaninterventions table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select careplaninterventions")
                End Try
                If dsStuff.Tables("linterv").Rows.Count > 0 Then
                    ReDim LinkedInterventions(dsStuff.Tables("linterv").Rows.Count - 1)
                    Dim TableRow As DataRow
                    Dim z As Integer = 0
                    For Each TableRow In dsStuff.Tables("linterv").Rows
                        LinkedInterventions(z).IntervType = TableRow("intervtype")
                        LinkedInterventions(z).shortdesc = TableRow("shortdesc")
                        LinkedInterventions(z).linktype = TableRow("linktype")
                        LinkedInterventions(z).intervention = TableRow("intervention")
                        LinkedInterventions(z).intervention_code = TableRow("intervention_code")
                        LinkedInterventions(z).intervention_desc = TableRow("intervention_desc")
                        LinkedInterventions(z).trainobj_linkkey = TableRow("trainobj_linkkey")
                        LinkedInterventions(z).so_instruct = TableRow("so_instruct")
                        LinkedInterventions(z).so_notes = TableRow("so_notes")
                        LinkedInterventions(z).so_cyclemon = TableRow("so_cyclemon")
                        LinkedInterventions(z).so_cycleday = TableRow("so_cycleday")
                        LinkedInterventions(z).signoff_cyclemon = TableRow("signoff_cyclemon")
                        LinkedInterventions(z).signoff_cycleday = TableRow("signoff_cycleday")
                        LinkedInterventions(z).so_title = TableRow("so_title")
                        LinkedInterventions(z).so_resp_key = TableRow("so_resp_key")
                        LinkedInterventions(z).so_discipline = TableRow("so_discipline")
                        LinkedInterventions(z).so_singoff = TableRow("so_singoff")
                        LinkedInterventions(z).medication = TableRow("medication")
                        LinkedInterventions(z).dosage = TableRow("dosage")
                        LinkedInterventions(z).route = TableRow("route")
                        LinkedInterventions(z).frequency = TableRow("frequency")
                        LinkedInterventions(z).psychotrop = TableRow("psychotrop")
                        LinkedInterventions(z).antidepress = TableRow("antidepress")
                        LinkedInterventions(z).seffects = TableRow("seffects")
                        LinkedInterventions(z).rx_notes = TableRow("rx_notes")
                        LinkedInterventions(z).devicetype = TableRow("devicetype")
                        LinkedInterventions(z).domainn = TableRow("domainn")
                        LinkedInterventions(z).namenumber = TableRow("namenumber")
                        LinkedInterventions(z).replaclife = TableRow("replaclife")
                        LinkedInterventions(z).mainttype = TableRow("mainttype")
                        LinkedInterventions(z).maintsched = TableRow("maintsched")
                        LinkedInterventions(z).how2get1 = TableRow("how2get1")
                        LinkedInterventions(z).careplan_key = TableRow("careplan_key")
                        LinkedInterventions(z).ninterv_key = TableRow("ninterv_key")
                        LinkedInterventions(z).careplaninterv_key = TableRow("careplaninterv_key")
                        LinkedInterventions(z).obj_key = TableRow("obj_key")
                        LinkedInterventions(z).objno = ""
                        If LinkedInterventions(z).linktype = "TO" Then
                            tq = "Select objno from objectiv where obj_key = '" + LinkedInterventions(z).obj_key.ToString.Trim + "'"
                            Try
                                StuffCmd.CommandText = tq
                                daStuff.SelectCommand = StuffCmd
                                daStuff.Fill(dsStuff, "objectiv")
                            Catch ex As Exception
                                MsgBox("Error: Unable to access objectiv table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select objectiv")
                            End Try
                            If dsStuff.Tables("objectiv").Rows.Count > 0 Then
                                LinkedInterventions(z).objno = dsStuff.Tables("objectiv").Rows(0)(0)
                            Else
                                LinkedInterventions(z).objno = ""
                            End If
                        ElseIf LinkedInterventions(z).linktype = "SO" Then
                            tq = "Select objno from servobj where servobj_key = '" + LinkedInterventions(z).obj_key.ToString.Trim + "'"
                            Try
                                StuffCmd.CommandText = tq
                                daStuff.SelectCommand = StuffCmd
                                daStuff.Fill(dsStuff, "servobj")
                            Catch ex As Exception
                                MsgBox("Error: Unable to access servobj table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select servobj")
                            End Try
                            If dsStuff.Tables("servobj").Rows.Count > 0 Then
                                LinkedInterventions(z).objno = dsStuff.Tables("servobj").Rows(0)(0)
                            Else
                                LinkedInterventions(z).objno = ""
                            End If
                        Else
                            LinkedInterventions(z).objno = ""
                        End If
                        z = z + 1
                    Next
                Else
                    ReDim LinkedInterventions(0)
                    LinkedInterventions(0).IntervType = ""
                    LinkedInterventions(0).shortdesc = ""
                    LinkedInterventions(0).linktype = ""
                    LinkedInterventions(0).intervention = ""
                    LinkedInterventions(0).intervention_code = -9
                    LinkedInterventions(0).intervention_desc = ""
                    LinkedInterventions(0).trainobj_linkkey = -9
                    LinkedInterventions(0).so_instruct = ""
                    LinkedInterventions(0).so_notes = ""
                    LinkedInterventions(0).so_cyclemon = 0
                    LinkedInterventions(0).so_cycleday = 0
                    LinkedInterventions(0).signoff_cyclemon = 0
                    LinkedInterventions(0).signoff_cycleday = 0
                    LinkedInterventions(0).so_title = ""
                    LinkedInterventions(0).so_resp_key = -9
                    LinkedInterventions(0).so_discipline = ""
                    LinkedInterventions(0).so_singoff = 0
                    LinkedInterventions(0).medication = ""
                    LinkedInterventions(0).dosage = ""
                    LinkedInterventions(0).route = ""
                    LinkedInterventions(0).frequency = ""
                    LinkedInterventions(0).psychotrop = False
                    LinkedInterventions(0).antidepress = False
                    LinkedInterventions(0).seffects = ""
                    LinkedInterventions(0).rx_notes = ""
                    LinkedInterventions(0).devicetype = ""
                    LinkedInterventions(0).domainn = ""
                    LinkedInterventions(0).namenumber = ""
                    LinkedInterventions(0).replaclife = ""
                    LinkedInterventions(0).mainttype = ""
                    LinkedInterventions(0).maintsched = ""
                    LinkedInterventions(0).how2get1 = ""
                    LinkedInterventions(0).careplan_key = -9
                    LinkedInterventions(0).ninterv_key = -9
                    LinkedInterventions(0).careplaninterv_key = -9
                    LinkedInterventions(0).obj_key = -9
                    LinkedInterventions(0).objno = ""
                End If
                '!' Load Planning items array
                '!'
                tq = "Select need, goal, careplan_key, ncpp_key from careplanplanningitems where careplan_key = " + CurCarePlanKey.ToString.Trim + " order by need"
                Try
                    StuffCmd.CommandText = tq
                    daStuff.SelectCommand = StuffCmd
                    daStuff.Fill(dsStuff, "lplanning")
                Catch ex As Exception
                    MsgBox("Error: Unable to access careplanplanningitems table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select careplanplanningitems")
                End Try
                If dsStuff.Tables("lplanning").Rows.Count > 0 Then
                    Dim z As Integer = 0
                    Dim TableRow As DataRow
                    ReDim LinkedPlanningItems(dsStuff.Tables("lplanning").Rows.Count - 1)
                    For Each TableRow In dsStuff.Tables("lplanning").Rows
                        LinkedPlanningItems(z).Need = TableRow("need")
                        LinkedPlanningItems(z).Goal = TableRow("goal")
                        LinkedPlanningItems(z).CarePlanKey = TableRow("careplan_key")
                        LinkedPlanningItems(z).NCPPkey = TableRow("ncpp_key")
                        z = z + 1
                    Next
                Else
                    ReDim LinkedPlanningItems(0)
                    LinkedPlanningItems(0).Need = ""
                    LinkedPlanningItems(0).Goal = ""
                    LinkedPlanningItems(0).CarePlanKey = -9
                    LinkedPlanningItems(0).NCPPkey = -9
                End If
                '!'
                '!' Load componenets linked to this type of care plan
                '!'
                '!'
                '!' Load conditions array
                '!'
                If FreeHand Then
                    tq = "Select conditionslib.condition, conditionslib.condtype, careplanlibkey, libcondlink.condition_key, libcondlink_key from libcondlink join conditionslib on conditionslib.condition_key = libcondlink.condition_key"
                Else
                    tq = "Select conditionslib.condition, conditionslib.condtype, careplanlibkey, libcondlink.condition_key, libcondlink_key from libcondlink join conditionslib on conditionslib.condition_key = libcondlink.condition_key where careplanlibkey=" + CurCarePlanLibKey.ToString.Trim
                End If
                Try
                    StuffCmd.CommandText = tq
                    daStuff.SelectCommand = StuffCmd
                    daStuff.Fill(dsStuff, "conditions")
                Catch ex As Exception
                    MsgBox("Error: Unable to access libcondlink table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select libcondlink")
                End Try
                If dsStuff.Tables("conditions").Rows.Count > 0 Then
                    Dim z As Integer = 0
                    Dim TableRow As DataRow
                    ReDim ConditionsRay(dsStuff.Tables("conditions").Rows.Count - 1)
                    For Each TableRow In dsStuff.Tables("conditions").Rows
                        ConditionsRay(z).Condition = TableRow("condition")
                        ConditionsRay(z).CondType = TableRow("condtype")
                        ConditionsRay(z).CarePlanLibKey = TableRow("careplanlibkey")
                        ConditionsRay(z).ConditionKey = TableRow("condition_key")
                        ConditionsRay(z).LibCondLinkKey = TableRow("libcondlink_key")
                        z = z + 1
                    Next
                    ReDim ConditionsRay(0)
                    ConditionsRay(0).Condition = ""
                    ConditionsRay(0).CondType = ""
                    ConditionsRay(0).CarePlanLibKey = -9
                    ConditionsRay(0).ConditionKey = -9
                    ConditionsRay(0).LibCondLinkKey = -9
                End If
                '!'
                '!' Load linked diseases
                '!'
                If FreeHand Then
                    tq = "Select icd9.title as title,icd9.type, careplanlibkey, libicd9link.icd9_key, libicd9link_key from libicd9link join icd9 on icd9.icd9_key = libicd9link.icd9_key"
                Else
                    tq = "Select icd9.title as title,icd9.type, careplanlibkey, libicd9link.icd9_key, libicd9link_key from libicd9link join icd9 on icd9.icd9_key = libicd9link.icd9_key where careplanlibkey=" + CurCarePlanLibKey.ToString.Trim
                End If
                Try
                    StuffCmd.CommandText = tq
                    daStuff.SelectCommand = StuffCmd
                    daStuff.Fill(dsStuff, "icd9")
                Catch ex As Exception
                    MsgBox("Error: Unable to access libicd9link table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select libicd9link")
                End Try
                If dsStuff.Tables("icd9").Rows.Count > 0 Then
                    Dim z As Integer = 0
                    Dim TableRow As DataRow
                    ReDim DiseaseRay(dsStuff.Tables("icd9").Rows.Count - 1)
                    For Each TableRow In dsStuff.Tables("icd9").Rows
                        DiseaseRay(z).Title = TableRow("title")
                        DiseaseRay(z).Type = TableRow("type")
                        DiseaseRay(z).ICD9key = TableRow("icd9_key")
                        DiseaseRay(z).CarePlanLibKey = TableRow("careplanlibkey")
                        DiseaseRay(z).LibICD9LinkKey = TableRow("libicd9link_key")
                    Next
                Else
                    ReDim DiseaseRay(0)
                    DiseaseRay(0).Title = ""
                    DiseaseRay(0).Type = ""
                    DiseaseRay(0).ICD9key = -9
                    DiseaseRay(0).CarePlanLibKey = -9
                    DiseaseRay(0).LibICD9LinkKey = -9
                End If
                '!'
                '!' Load linked interventions
                '!'
                tq = "Select nurseintervlib.intervtype, nurseintervlib.shortdesc,nurseintervlib.linktype,nurseintervlib.intervention,nurseintervlib.intervention_code,nurseintervlib.intervention_desc,nurseintervlib.trainobj_linkkey,"
                tq = tq + "nurseintervlib.so_instruct,nurseintervlib.so_notes,nurseintervlib.so_cyclemon,nurseintervlib.so_cycleday,nurseintervlib.signoff_cyclemon,nurseintervlib.signoff_cycleday,nurseintervlib.so_title,nurseintervlib.so_resp_key,"
                tq = tq + "nurseintervlib.so_discipline,nurseintervlib.so_signoff,nurseintervlib.medication,nurseintervlib.dosage,nurseintervlib.route,nurseintervlib.frequency,nurseintervlib.psychotrop,nurseintervlib.antidepress,nurseintervlib.seffects,"
                tq = tq + "nurseintervlib.rx_notes,nurseintervlib.devicetype,nurseintervlib.domainn,nurseintervlib.namenumber,nurseintervlib.replaclife,nurseintervlib.mainttype,nurseintervlib.maintsched,nurseintervlib.how2get1,careplanlibkey,"
                tq = tq + "nurseintervlib.NurseInterv_key,libnintervlink_key from libnintervlink join nurseintervlib on nurseintervlib.nurseinterv_key = libnintervlink.nurseinterv_key"
                If Not FreeHand Then
                    tq = tq + " where careplanlibkey = " + CurCarePlanLibKey.ToString.Trim
                End If
                tq = tq + " order by shortdesc"
                Try
                    StuffCmd.CommandText = tq
                    daStuff.SelectCommand = StuffCmd
                    daStuff.Fill(dsStuff, "interventions")
                Catch ex As Exception
                    MsgBox("Error: Unable to access libnintervlink table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select libnintervlink")
                End Try
                If dsStuff.Tables("interventions").Rows.Count > 0 Then
                    Dim z As Integer = 0
                    Dim TableRow As DataRow
                    ReDim InterventionRay(dsStuff.Tables("interventions").Rows.Count - 1)
                    For Each TableRow In dsStuff.Tables("interventions").Rows
                        InterventionRay(z).intervtype = TableRow("intervtype")
                        InterventionRay(z).shortdesc = TableRow("shortdesc")
                        InterventionRay(z).linktype = TableRow("linktype")
                        InterventionRay(z).intervention = TableRow("intervention")
                        InterventionRay(z).intervention_code = TableRow("intervention_code")
                        InterventionRay(z).intervention_desc = TableRow("intervention_desc")
                        InterventionRay(z).trainobj_linkkey = TableRow("trainobj_linkkey")
                        InterventionRay(z).so_instruct = TableRow("so_instruct")
                        InterventionRay(z).so_notes = TableRow("so_notes")
                        InterventionRay(z).so_cyclemon = TableRow("so_cyclemon")
                        InterventionRay(z).so_cycleday = TableRow("so_cycleday")
                        InterventionRay(z).signoff_cyclemon = TableRow("signoff_cyclemon")
                        InterventionRay(z).signoff_cycleday = TableRow("signoff_cycleday")
                        InterventionRay(z).so_title = TableRow("so_title")
                        InterventionRay(z).so_resp_key = TableRow("so_resp_key")
                        InterventionRay(z).so_discipline = TableRow("so_discipline")
                        InterventionRay(z).so_signoff = TableRow("so_signoff")
                        InterventionRay(z).medication = TableRow("medication")
                        InterventionRay(z).dosage = TableRow("dosage")
                        InterventionRay(z).route = TableRow("route")
                        InterventionRay(z).frequency = TableRow("frequency")
                        InterventionRay(z).psychotrop = TableRow("psychotrop")
                        InterventionRay(z).antidepress = TableRow("antidepress")
                        InterventionRay(z).seffects = TableRow("seffects")
                        InterventionRay(z).rx_notes = TableRow("rx_notes")
                        InterventionRay(z).devicetype = TableRow("devicetype")
                        InterventionRay(z).domainn = TableRow("domainn")
                        InterventionRay(z).namenumber = TableRow("namenumber")
                        InterventionRay(z).replaclife = TableRow("replaclife")
                        InterventionRay(z).mainttype = TableRow("mainttype")
                        InterventionRay(z).maintsched = TableRow("maintsched")
                        InterventionRay(z).how2get1 = TableRow("how2get1")
                        InterventionRay(z).careplanlibkey = TableRow("careplanlibkey")
                        InterventionRay(z).NurseInterv_key = TableRow("NurseInterv_key")
                        InterventionRay(z).libnintervlink_key = TableRow("libnintervlink_key")
                        InterventionRay(z).objkey = 0
                        z = z + 1
                    Next
                Else
                    ReDim InterventionRay(0)
                    InterventionRay(0).intervtype = ""
                    InterventionRay(0).shortdesc = ""
                    InterventionRay(0).linktype = ""
                    InterventionRay(0).intervention = ""
                    InterventionRay(0).intervention_code = 0
                    InterventionRay(0).intervention_desc = ""
                    InterventionRay(0).trainobj_linkkey = -9
                    InterventionRay(0).so_instruct = ""
                    InterventionRay(0).so_notes = ""
                    InterventionRay(0).so_cyclemon = 0
                    InterventionRay(0).so_cycleday = 0
                    InterventionRay(0).signoff_cyclemon = 0
                    InterventionRay(0).signoff_cycleday = 0
                    InterventionRay(0).so_title = ""
                    InterventionRay(0).so_resp_key = -9
                    InterventionRay(0).so_discipline = ""
                    InterventionRay(0).so_signoff = 0
                    InterventionRay(0).medication = ""
                    InterventionRay(0).dosage = ""
                    InterventionRay(0).route = ""
                    InterventionRay(0).frequency = ""
                    InterventionRay(0).psychotrop = False
                    InterventionRay(0).antidepress = False
                    InterventionRay(0).seffects = ""
                    InterventionRay(0).rx_notes = ""
                    InterventionRay(0).devicetype = ""
                    InterventionRay(0).domainn = ""
                    InterventionRay(0).namenumber = ""
                    InterventionRay(0).replaclife = ""
                    InterventionRay(0).mainttype = ""
                    InterventionRay(0).maintsched = ""
                    InterventionRay(0).how2get1 = ""
                    InterventionRay(0).careplanlibkey = -9
                    InterventionRay(0).NurseInterv_key = -9
                    InterventionRay(0).libnintervlink_key = -9
                    InterventionRay(0).objkey = 0
                End If
                '!'
                '!' Load linked planning items
                '!'
                tq = "Select ncpplanninglib.need, ncpplanninglib.goals as goal, careplanlibkey, libnplanlink.ncpp_key, libnplanlink_key from libnplanlink join ncpplanninglib on ncpplanninglib.ncpp_key = libnplanlink.ncpp_key"
                If Not FreeHand Then
                    tq = tq + " where careplanlibkey=" + CurCarePlanLibKey.ToString.Trim
                End If
                Try
                    StuffCmd.CommandText = tq
                    daStuff.SelectCommand = StuffCmd
                    daStuff.Fill(dsStuff, "planning")
                Catch ex As Exception
                    MsgBox("Error: Unable to access libnplanlink table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select libnplanlink")
                End Try
                If dsStuff.Tables("planning").Rows.Count > 0 Then
                    Dim z As Integer = 0
                    Dim TableRow As DataRow
                    ReDim PlanningItemsRay(dsStuff.Tables("planning").Rows.Count - 1)
                    For Each TableRow In dsStuff.Tables("planning").Rows
                        PlanningItemsRay(z).Need = TableRow("need")
                        PlanningItemsRay(z).Goal = TableRow("goal")
                        PlanningItemsRay(z).CarePlanLibKey = TableRow("careplanlibkey")
                        PlanningItemsRay(z).NCCPkey = TableRow("ncpp_key")
                        PlanningItemsRay(z).LibNPlanLinkKey = TableRow("libnplanlink_key")
                        z = z + 1
                    Next
                Else
                    ReDim PlanningItemsRay(0)
                    PlanningItemsRay(0).Need = ""
                    PlanningItemsRay(0).Goal = ""
                    PlanningItemsRay(0).CarePlanLibKey = -9
                    PlanningItemsRay(0).NCCPkey = -9
                    PlanningItemsRay(0).LibNPlanLinkKey = -9
                End If
            Else
                ReDim PlanningItemsRay(0)
                PlanningItemsRay(0).Need = ""
                PlanningItemsRay(0).Goal = ""
                PlanningItemsRay(0).CarePlanLibKey = -9
                PlanningItemsRay(0).NCCPkey = -9
                PlanningItemsRay(0).LibNPlanLinkKey = -9
                ReDim InterventionRay(0)
                InterventionRay(0).intervtype = ""
                InterventionRay(0).shortdesc = ""
                InterventionRay(0).linktype = ""
                InterventionRay(0).intervention = ""
                InterventionRay(0).intervention_code = 0
                InterventionRay(0).intervention_desc = ""
                InterventionRay(0).trainobj_linkkey = -9
                InterventionRay(0).so_instruct = ""
                InterventionRay(0).so_notes = ""
                InterventionRay(0).so_cyclemon = 0
                InterventionRay(0).so_cycleday = 0
                InterventionRay(0).signoff_cyclemon = 0
                InterventionRay(0).signoff_cycleday = 0
                InterventionRay(0).so_title = ""
                InterventionRay(0).so_resp_key = -9
                InterventionRay(0).so_discipline = ""
                InterventionRay(0).so_signoff = 0
                InterventionRay(0).medication = ""
                InterventionRay(0).dosage = ""
                InterventionRay(0).route = ""
                InterventionRay(0).frequency = ""
                InterventionRay(0).psychotrop = False
                InterventionRay(0).antidepress = False
                InterventionRay(0).seffects = ""
                InterventionRay(0).rx_notes = ""
                InterventionRay(0).devicetype = ""
                InterventionRay(0).domainn = ""
                InterventionRay(0).namenumber = ""
                InterventionRay(0).replaclife = ""
                InterventionRay(0).mainttype = ""
                InterventionRay(0).maintsched = ""
                InterventionRay(0).how2get1 = ""
                InterventionRay(0).careplanlibkey = -9
                InterventionRay(0).NurseInterv_key = -9
                InterventionRay(0).libnintervlink_key = -9
                InterventionRay(0).objkey = 0
                ReDim DiseaseRay(0)
                DiseaseRay(0).Title = ""
                DiseaseRay(0).Type = ""
                DiseaseRay(0).ICD9key = -9
                DiseaseRay(0).CarePlanLibKey = -9
                DiseaseRay(0).LibICD9LinkKey = -9
                ReDim ConditionsRay(0)
                ConditionsRay(0).Condition = ""
                ConditionsRay(0).CondType = ""
                ConditionsRay(0).CarePlanLibKey = -9
                ConditionsRay(0).ConditionKey = -9
                ConditionsRay(0).LibCondLinkKey = -9
                ReDim LinkedPlanningItems(0)
                LinkedPlanningItems(0).Need = ""
                LinkedPlanningItems(0).Goal = ""
                LinkedPlanningItems(0).CarePlanKey = -9
                LinkedPlanningItems(0).NCPPkey = -9
                ReDim LinkedInterventions(0)
                LinkedInterventions(0).IntervType = ""
                LinkedInterventions(0).shortdesc = ""
                LinkedInterventions(0).linktype = ""
                LinkedInterventions(0).intervention = ""
                LinkedInterventions(0).intervention_code = 0
                LinkedInterventions(0).intervention_desc = ""
                LinkedInterventions(0).trainobj_linkkey = -9
                LinkedInterventions(0).so_instruct = ""
                LinkedInterventions(0).so_notes = ""
                LinkedInterventions(0).so_cyclemon = 0
                LinkedInterventions(0).so_cycleday = 0
                LinkedInterventions(0).signoff_cyclemon = 0
                LinkedInterventions(0).signoff_cycleday = 0
                LinkedInterventions(0).so_title = ""
                LinkedInterventions(0).so_resp_key = -9
                LinkedInterventions(0).so_discipline = ""
                LinkedInterventions(0).so_singoff = 0
                LinkedInterventions(0).medication = ""
                LinkedInterventions(0).dosage = ""
                LinkedInterventions(0).route = ""
                LinkedInterventions(0).frequency = ""
                LinkedInterventions(0).psychotrop = False
                LinkedInterventions(0).antidepress = False
                LinkedInterventions(0).seffects = ""
                LinkedInterventions(0).rx_notes = ""
                LinkedInterventions(0).devicetype = ""
                LinkedInterventions(0).domainn = ""
                LinkedInterventions(0).namenumber = ""
                LinkedInterventions(0).replaclife = ""
                LinkedInterventions(0).mainttype = ""
                LinkedInterventions(0).maintsched = ""
                LinkedInterventions(0).how2get1 = ""
                LinkedInterventions(0).careplan_key = -9
                LinkedInterventions(0).ninterv_key = -9
                LinkedInterventions(0).careplaninterv_key = -9
                LinkedInterventions(0).obj_key = -9
                LinkedInterventions(0).objno = ""
                ReDim LinkedDiseases(0)
                LinkedDiseases(0).Title = ""
                LinkedDiseases(0).Type = ""
                LinkedDiseases(0).Icd9Key = -9
                LinkedDiseases(0).CarePlanKey = -9
                LinkedDiseases(0).CPDiseaseKey = -9
                ReDim LinkedConditions(0)
                LinkedConditions(0).Condition = ""
                LinkedConditions(0).ConditionType = ""
                LinkedConditions(0).CarePlanKey = -9
                LinkedConditions(0).ConditionKey = -9
            End If

            'Update List boxes

            'LinkedConditions
            Dim k, i As Integer
            Dim ItemFound As Boolean
            Dim Item As String
            .ConditionList.Items.Clear()
            For k = 0 To ConditionsRay.GetUpperBound(0)
                ItemFound = False
                Item = ConditionsRay(k).Condition
                For i = 0 To LinkedConditions.GetUpperBound(0)
                    If LinkedConditions(i).Condition = ConditionsRay(k).Condition Then
                        ItemFound = True
                        Exit For
                    End If
                Next
                If Item <> Nothing AndAlso Item.Trim <> "" Then
                    If Not ItemFound Then
                        'Me.List1.Items.Add(ConditionsRay(k, 0))
                        .ConditionList.Items.Add(Item, False)
                    Else
                        .ConditionList.Items.Add(Item, True)
                    End If
                End If
            Next

            'LinkedDiseases
            .DiseaseList.Items.Clear()
            For k = 0 To DiseaseRay.GetUpperBound(0)
                ItemFound = False
                Item = DiseaseRay(k).Title
                For i = 0 To LinkedDiseases.GetUpperBound(0)
                    If LinkedDiseases(i).Title = DiseaseRay(k).Title Then
                        ItemFound = True
                        Exit For
                    End If
                Next
                If Item <> Nothing AndAlso Item.Trim <> "" Then
                    If ItemFound Then
                        .DiseaseList.Items.Add(Item, True)
                    Else
                        .DiseaseList.Items.Add(Item, False)
                    End If
                End If
            Next

            'LinkedInterventions
            .IntervList.Items.Clear()
            For k = 0 To InterventionRay.GetUpperBound(0)
                ItemFound = False
                'Item = InterventionRay(k, 0) + Chr(9) + InterventionRay(k, 1) + Chr(9) + InterventionRay(k, 2)
                Item = InterventionRay(k).shortdesc + Chr(9) + InterventionRay(k).intervtype + Chr(9) + InterventionRay(k).linktype
                For i = 0 To LinkedInterventions.GetUpperBound(0)
                    If LinkedInterventions(i).shortdesc + LinkedInterventions(i).linktype = InterventionRay(k).shortdesc + InterventionRay(k).linktype Then
                        ItemFound = True
                        Exit For
                    End If
                Next
                If Item <> Nothing AndAlso Item.Trim <> "" Then
                    If ItemFound Then
                        .IntervList.Items.Add(Item, True)
                    Else
                        .IntervList.Items.Add(Item, False)
                    End If
                End If
            Next

            'LinkedPlanningItems(0, 4)              PlanningItemsRay(0, 2)
            .PlanningList.Items.Clear()
            For k = 0 To PlanningItemsRay.GetUpperBound(0)
                ItemFound = False
                Item = PlanningItemsRay(k).Need + Chr(9) + PlanningItemsRay(k).Goal
                For i = 0 To LinkedPlanningItems.GetUpperBound(0)
                    If LinkedPlanningItems(i).Need + LinkedPlanningItems(i).Goal = PlanningItemsRay(k).Need + PlanningItemsRay(k).Goal Then
                        ItemFound = True
                        Exit For
                    End If
                Next
                If Item <> Nothing AndAlso Item.Trim <> "" Then
                    If ItemFound Then
                        .PlanningList.Items.Add(Item, True)
                    Else
                        .PlanningList.Items.Add(Item, False)
                    End If
                End If
            Next
        End With 'oCarePlans

    End Sub
    Private Sub LoadMiscStuff()
        If Not StuffConnectionOpen Then
            GetStuffConnection()
            StuffConnectionOpen = True
        Else
            dsStuff.Clear()
        End If
        Dim tq As String = "select objno, servobj_key from servobj where client_key = '" + openclikey.ToString.Trim + "' and completed='01/01/1900'"

        Try
            StuffCmd.CommandText = tq
            daStuff.SelectCommand = StuffCmd
            daStuff.Fill(dsStuff, "sobjno")
            If dsStuff.Tables("sobjno").Rows.Count > 0 Then
                ReDim AllServObj(dsStuff.Tables("sobjno").Rows.Count - 1)
                Dim z As Integer = 0
                Dim TableRow As DataRow
                For Each TableRow In dsStuff.Tables("sobjno").Rows
                    AllServObj(z).ObjNo = TableRow("objno").trim
                    AllServObj(z).ObjKey = TableRow("servobj_key")
                    z = z + 1
                Next
            Else
                ReDim AllServObj(0)
                AllServObj(0).ObjNo = ""
                AllServObj(0).ObjKey = -9
            End If
        Catch ex As Exception
            MsgBox("Error: Unable to access Servobj table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Servobj")
        End Try
        ' Determine if this user want to see warning message when deleting Objectives from the care plan
        tq = "select showobjdelmsg from staff where staff_key = " + userstafky.ToString.Trim
        Try
            StuffCmd.CommandText = tq
            daStuff.SelectCommand = StuffCmd
            daStuff.Fill(dsStuff, "delflag")
            If dsStuff.Tables("delflag").Rows.Count > 0 Then
                ShowObjDelMsg = dsStuff.Tables("delflag").Rows(0)(0)
            Else
                ShowObjDelMsg = True
            End If
        Catch ex As Exception
            MsgBox("Error: Unable to access Staff table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Staff")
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
    Private Sub StartCarePlansTransaction()
        GetCarePlansConnection()
        CarePlansTrans = CarePlansConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        CarePlansCmd.Transaction = CarePlansTrans
        CarePlansTransCommitted = False
    End Sub
    Private Sub LoadNCPdata()
        If CarePlansTransCommitted Then
            StartCarePlansTransaction()
        End If
        Dim tq As String = "Select careplanname, startdate, enddate, is_current, memo, diagnosis, subjectivedata, objectivedata, etiology, evaluation,completeddate, dsm4_key, staff_key, client_key, careplanlib_key,careplan_key from careplan where client_key = " + openclikey.ToString.Trim + " and is_current = " + IIf(past = False, "1", "0") + " order by careplanname"
        ' 0. careplanname, 
        ' 1. StartDate, 
        ' 2. enddate, 
        ' 3. is_current, 
        ' 4. memo, 
        ' 5. diagnosis, 
        ' 6. subjectivedata, 
        ' 7. objectivedata, 
        ' 8. etiology, 
        ' 9. evaluation, 
        '10. completeddate, 
        '11. dsm4_key, 
        '12. staff_key, 
        '13. client_key, 
        '14. careplanlib_key, 
        '15. careplan_key
        Try
            CarePlansCmd.CommandText = tq
            daCarePlans.SelectCommand = CarePlansCmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daCarePlans)
            daCarePlans.Fill(dsCarePlans, "careplan")
            Try
                daCarePlans.InsertCommand = cb.GetInsertCommand()
            Catch ex2 As Exception
                MsgBox("Unable to create Insert Command - careplan :" + ex2.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            Try
                daCarePlans.UpdateCommand = cb.GetUpdateCommand
            Catch ex2 As Exception
                MsgBox("Unable to create Update Command - careplan :" + ex2.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            Try
                daCarePlans.DeleteCommand = cb.GetDeleteCommand
            Catch ex2 As Exception
                MsgBox("Unable to create Delete Command - careplan :" + ex2.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try

        Catch ex As Exception
            MsgBox("Error: Unable to access careplan table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select careplan")
        End Try

    End Sub

    Private Function GetCarePlansConnection() As OdbcConnection
        Try
            CarePlansConnection.Open()
            CarePlansCmd = CarePlansConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create CarePlans Connection")
        End Try
        Return CarePlansConnection
    End Function
    Private Sub PerformLogicBindings()
        With oCarePlans
            AddHandler .GSel1.DataGrid.CurrentCellChanged, AddressOf ActionOn_Gsel1_DataGrid_CurrentCellChanged
            AddHandler .GSel1.gInsert.Click, AddressOf ActionOn_Gsel1_Insert_Click
            AddHandler .GSel1.gEdit.Click, AddressOf ActionOn_Gsel1_Edit_Click
            AddHandler .GSel1.gDelete.Click, AddressOf ActionOn_Gsel1_Delete_Click
            AddHandler .GSel1.gOK.Click, AddressOf ActionOn_Gsel1_Ok_Click
            AddHandler .GSel1.gCancel.Click, AddressOf ActionOn_Gsel1_Cancel_Click
            AddHandler .btnApply.Click, AddressOf ActionOn_Apply_Click
            AddHandler .btnCancel.Click, AddressOf ActionOn_Cancel_Click
            AddHandler .btnOK.Click, AddressOf ActionOn_Ok_Click
            AddHandler .Edit1.GotFocus, AddressOf ActionOn_Edit1_GotFocus
            AddHandler .Edit2.GotFocus, AddressOf ActionOn_Edit2_GotFocus
            AddHandler .Edit3.GotFocus, AddressOf ActionOn_Edit3_GotFocus
            AddHandler .Edit4.GotFocus, AddressOf ActionOn_Edit4_GotFocus
            AddHandler .Edit5.GotFocus, AddressOf ActionOn_Edit5_GotFocus
            AddHandler .Edit6.GotFocus, AddressOf ActionOn_Edit6_GotFocus
            AddHandler .GSel1.DataGrid.GotFocus, AddressOf ActionOnDisableSpellChkr
            AddHandler .GSel1.gInsert.GotFocus, AddressOf ActionOnDisableSpellChkr
            AddHandler .GSel1.gEdit.GotFocus, AddressOf ActionOnDisableSpellChkr
            AddHandler .GSel1.gDelete.GotFocus, AddressOf ActionOnDisableSpellChkr
            AddHandler .GSel1.gOK.GotFocus, AddressOf ActionOnDisableSpellChkr
            AddHandler .GSel1.gCancel.GotFocus, AddressOf ActionOnDisableSpellChkr
            AddHandler .StartDate.GotFocus, AddressOf ActionOnDisableSpellChkr
            AddHandler .EndDate.GotFocus, AddressOf ActionOnDisableSpellChkr
            AddHandler .CompDate.GotFocus, AddressOf ActionOnDisableSpellChkr
            AddHandler .Combo1.GotFocus, AddressOf ActionOnDisableSpellChkr
            AddHandler .ConditionList.GotFocus, AddressOf ActionOnDisableSpellChkr
            AddHandler .DiseaseList.GotFocus, AddressOf ActionOnDisableSpellChkr
            AddHandler .PlanningList.GotFocus, AddressOf ActionOnDisableSpellChkr
            AddHandler .IntervList.GotFocus, AddressOf ActionOnDisableSpellChkr
            AddHandler .Button1.GotFocus, AddressOf ActionOnDisableSpellChkr

        End With 'oCarePlans
    End Sub

    Friend Sub ActionOn_Gsel1_DataGrid_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs)

        oCarePlans.BindingContext(dsCarePlans.Tables("careplan")).EndCurrentEdit()
        daCarePlans.Update(dsCarePlans.Tables("careplan"))
        LoadComponents()

    End Sub 'ActionOnDataGrid1_CurrentCellChanged

    Friend Sub ActionOn_Gsel1_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCarePlans
            InEdit = False
            .GSel1.DataGrid.ReadOnly = False
            .GSel1.DataGrid.AllowNavigation = True
            .GSel1.DataGrid.Enabled = True
            Try
                .BindingContext(dsCarePlans.Tables("careplan")).EndCurrentEdit()
                .BindingContext(dsCarePlans.Tables("careplan")).Position = .BindingContext(dsCarePlans.Tables("careplan")).Count - 1
                .BindingContext(dsCarePlans.Tables("careplan")).AddNew()
                .BindingContext(dsCarePlans.Tables("careplan")).Position = .BindingContext(dsCarePlans.Tables("careplan")).Count - 1
                Dim NewRowDex As Integer = .BindingContext(dsCarePlans.Tables("careplan")).Position
                ' 0. careplanname, 
                ' 1. StartDate, 
                ' 2. enddate, 
                ' 3. is_current, 
                ' 4. memo, 
                ' 5. diagnosis, 
                ' 6. subjectivedata, 
                ' 7. objectivedata, 
                ' 8. etiology, 
                ' 9. evaluation, 
                '10. completeddate, 
                '11. dsm4_key, 
                '12. staff_key, 
                '13. client_key, 
                '14. careplanlib_key, 
                '15. careplan_key
                dsCarePlans.Tables(0).Rows(NewRowDex)(0) = ""
                dsCarePlans.Tables(0).Rows(NewRowDex)(1) = Now
                dsCarePlans.Tables(0).Rows(NewRowDex)(2) = #1/1/1900#
                dsCarePlans.Tables(0).Rows(NewRowDex)(3) = True
                dsCarePlans.Tables(0).Rows(NewRowDex)(4) = ""
                dsCarePlans.Tables(0).Rows(NewRowDex)(5) = ""
                dsCarePlans.Tables(0).Rows(NewRowDex)(6) = ""
                dsCarePlans.Tables(0).Rows(NewRowDex)(7) = ""
                dsCarePlans.Tables(0).Rows(NewRowDex)(8) = ""
                dsCarePlans.Tables(0).Rows(NewRowDex)(9) = ""
                dsCarePlans.Tables(0).Rows(NewRowDex)(10) = #1/1/1900#
                dsCarePlans.Tables(0).Rows(NewRowDex)(11) = 0
                dsCarePlans.Tables(0).Rows(NewRowDex)(12) = 0
                dsCarePlans.Tables(0).Rows(NewRowDex)(13) = openclikey
                dsCarePlans.Tables(0).Rows(NewRowDex)(14) = 0
                dsCarePlans.Tables(0).Rows(NewRowDex)(15) = -1

                .GSel1.DataGrid.CurrentRowIndex = .BindingContext(dsCarePlans.Tables("careplan")).Count - 1
                .GSel1.DataGrid.Refresh()
                .Refresh()
                dsCarePlans.Tables("careplan").Rows(.GSel1.DataGrid.CurrentRowIndex)(15) = GetaKey("careplan")
            Catch ex As Exception
                MsgBox("Error encountered trying to add a new row to the CarePlans dataset - " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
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
            Enabler(True)
            Dim UserSaid As MsgBoxResult
            FreeHand = False
            UserSaid = MsgBox("Would you like to choose one from the library?", MsgBoxStyle.Question + MsgBoxStyle.YesNo)
            If UserSaid = MsgBoxResult.Yes Then
                Dim NurseingCarePlanLibForm As New NursingCarePlanLib
                FromCarePlan = True
                ReDim NewCP(0)
                NewCP(0).careplanname = dsCarePlans.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(0)
                NewCP(0).StartDate = dsCarePlans.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(1)
                NewCP(0).enddate = dsCarePlans.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(2)
                NewCP(0).is_current = dsCarePlans.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(3)
                NewCP(0).memo = dsCarePlans.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(4)
                NewCP(0).diagnosis = dsCarePlans.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(5)
                NewCP(0).subjectivedata = dsCarePlans.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(6)
                NewCP(0).objectivedata = dsCarePlans.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(7)
                NewCP(0).etiology = dsCarePlans.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(8)
                NewCP(0).evaluation = dsCarePlans.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(9)
                NewCP(0).completeddate = dsCarePlans.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(10)
                NewCP(0).dsm4_key = dsCarePlans.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(11)
                NewCP(0).staff_key = dsCarePlans.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(12)
                NewCP(0).client_key = dsCarePlans.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(13)
                NewCP(0).careplanlib_key = dsCarePlans.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(14)
                NewCP(0).careplan_key = dsCarePlans.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(15)
                NurseingCarePlanLibForm.ShowDialog()
                NurseingCarePlanLibForm.Dispose()
                If NewCP(0).careplanname.Trim = "SELECT CANCELED" Then
                    FreeHand = True
                Else
                    dsCarePlans.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(0) = NewCP(0).careplanname
                    dsCarePlans.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(5) = NewCP(0).diagnosis
                    dsCarePlans.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(6) = NewCP(0).subjectivedata
                    dsCarePlans.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(7) = NewCP(0).objectivedata
                    dsCarePlans.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(8) = NewCP(0).etiology
                    dsCarePlans.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(9) = NewCP(0).evaluation
                    dsCarePlans.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(14) = NewCP(0).careplanlib_key
                End If

                LoadComponents()
                ReDim CPSelectedInterv(InterventionRay.GetUpperBound(0))
                ReDim CPObjNo(InterventionRay.GetUpperBound(0))
                ReDim CPObjKeys(InterventionRay.GetUpperBound(0))
                Dim z As Integer
                For z = 0 To InterventionRay.GetUpperBound(0)
                    CPSelectedInterv(z) = False
                    CPObjNo(z) = ""
                    CPObjKeys(z) = -9
                Next
                If "" <> InterventionRay(0).shortdesc Then
                    Dim LinkTypeRay(InterventionRay.GetUpperBound(0)) As String
                    Dim DescRay(InterventionRay.GetUpperBound(0)) As String
                    Dim r As Integer
                    For r = 0 To InterventionRay.GetUpperBound(0)
                        LinkTypeRay(r) = InterventionRay(r).linktype
                        DescRay(r) = InterventionRay(r).shortdesc
                    Next
                    Dim SObjNo(AllServObj.GetUpperBound(0)) As String
                    For r = 0 To AllServObj.GetUpperBound(0)
                        SObjNo(r) = AllServObj(r).ObjNo
                    Next
                    Dim NCobjForm As NCareObj
                    NCobjForm = New NCareObj(LinkTypeRay, DescRay, CPSelectedInterv, CPObjNo, CPObjKeys, SObjNo, dsCarePlans.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(1), dsCarePlans.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(2))
                    NCobjForm.ShowDialog()
                    NCobjForm.Dispose()
                    Dim mojo As Integer
                    Dim Item As String
                    .IntervList.Items.Clear()
                    For mojo = 0 To CPSelectedInterv.GetUpperBound(0) 'alen(thisform.cpselectedinterv, 1)
                        ' for each true move that intervention to the right side list
                        Item = InterventionRay(mojo).shortdesc + Chr(9) + InterventionRay(mojo).intervtype + Chr(9) + InterventionRay(mojo).linktype
                        If CPSelectedInterv(mojo) Then
                            .IntervList.Items.Add(Item, True) '        thisform.pageframe1.page5.list1.Selected[mojo]=.t.
                            GenObjSQL(mojo)
                        Else
                            .IntervList.Items.Add(Item, False)
                        End If
                    Next
                    'calledfrominsert = False
                    'thisform.pageframe1.page5.command1.Click()
                    'thisform.calledfrominsert=.f.
                Else
                End If
            Else
                FreeHand = True
                LoadComponents()
            End If
        End With 'oCarePlans

    End Sub 'ActionOn_g1Insert_Click

    Friend Sub ActionOn_Gsel1_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCarePlans
            dsCarePlans.Tables("careplan").Rows(.GSel1.DataGrid.CurrentRowIndex).BeginEdit()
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
        End With 'oCarePlans

        Enabler(True)

    End Sub 'ActionOn_g1Edit_Click

    Friend Sub ActionOn_Gsel1_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCarePlans
            .BindingContext(dsCarePlans.Tables("careplan")).RemoveAt(.GSel1.DataGrid.CurrentRowIndex)
            dsCarePlans.Tables("careplan").Rows(.GSel1.DataGrid.CurrentRowIndex).EndEdit()
            daCarePlans.Update(dsCarePlans.Tables("careplan"))
        End With 'oCarePlans

    End Sub 'ActionOn_g1Delete_Click

    Friend Sub ActionOn_Gsel1_Ok_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCarePlans
            If "" <> dsCarePlans.Tables("careplan").Rows(.GSel1.DataGrid.CurrentRowIndex)(0).trim Then
                dsCarePlans.Tables("careplan").Rows(.GSel1.DataGrid.CurrentRowIndex).EndEdit()
                Try
                    daCarePlans.Update(dsCarePlans.Tables("careplan"))
                Catch ex As Exception
                    MsgBox("Unable to save changes - " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                End Try
                InEdit = False
                .GSel1.gDelete.Enabled = CanDeleteCarePlans
                .GSel1.gInsert.Enabled = CanInsertCarePlans
                .GSel1.gEdit.Enabled = CanEditCarePlans
                .GSel1.gDelete.Visible = True
                .GSel1.gEdit.Visible = True
                .GSel1.gInsert.Visible = True
                .GSel1.gOK.Visible = False
                .GSel1.gCancel.Visible = False
            Else
                Dim usersaid As MsgBoxResult
                usersaid = MsgBox("You must enter a Condition.  Click OK to try again.  Click Cancel to abandon.", MsgBoxStyle.Exclamation + MsgBoxStyle.OkCancel)
                If usersaid = vbCancel Then
                    ActionOn_Gsel1_Cancel_Click(sender, e)
                End If
            End If
        End With 'oCarePlans

        UpdateLinkItems()
        Enabler(False)

    End Sub 'ActionOn_g1Ok_Click

    Friend Sub ActionOn_Gsel1_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oCarePlans
            .BindingContext(dsCarePlans.Tables("careplan")).CancelCurrentEdit()
            If InEdit Then
                dsCarePlans.Tables("careplan").Rows(.GSel1.DataGrid.CurrentRowIndex).CancelEdit()
                dsCarePlans.Tables("careplan").Rows(.GSel1.DataGrid.CurrentRowIndex).RejectChanges()
            Else
                .BindingContext(dsCarePlans.Tables("careplan")).RemoveAt(.GSel1.DataGrid.CurrentRowIndex)
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel1.DataGrid.DataSource, .GSel1.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel1.DataGrid.Refresh()
            InEdit = False
            .GSel1.gDelete.Enabled = CanDeleteCarePlans
            .GSel1.gInsert.Enabled = CanInsertCarePlans
            .GSel1.gEdit.Enabled = CanEditCarePlans
            .GSel1.gDelete.Visible = True
            .GSel1.gEdit.Visible = True
            .GSel1.gInsert.Visible = True
            .GSel1.gOK.Visible = False
            .GSel1.gCancel.Visible = False
        End With 'oCarePlans

        UpdateLinkItems()
        Enabler(False)

    End Sub 'ActionOn_g1Cancel_Click
    Private Sub UpdateLinkItems()
        Dim tq As String
        'LinkedConditions(0, 3)                 ConditionsRay(0, 2)
        Dim k, i As Integer
        Dim ItemFound As Boolean
        Dim Item_key As String
        Dim new_key As String

        With oCarePlans
            For k = 0 To .ConditionList.CheckedItems.Count - 1
                ItemFound = False
                For i = 0 To LinkedConditions.GetUpperBound(0)
                    If LinkedConditions(i).Condition = .ConditionList.CheckedItems.Item(k) Then
                        ItemFound = True
                        Exit For
                    End If
                Next
                'Public Structure struLCond
                '        Public Condition As String
                '        Public ConditionType As String
                '        Public CarePlanKey As Integer
                '        Public ConditionKey As Integer
                'End Structure

                If Not ItemFound Then
                    For i = 0 To ConditionsRay.GetUpperBound(0)
                        If ConditionsRay(i).Condition = .ConditionList.CheckedItems.Item(k) Then
                            tq = "Insert into careplanconditions (condition, conditiontype, careplan_key, condition_key) values ("
                            tq = tq + ConditionsRay(i).ConditionKey.ToString.Trim '1. condition_key()
                            tq = tq + "," + ConditionsRay(i).CondType '1. condition_key()
                            tq = tq + "," + dsCarePlans.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(15).ToString.Trim
                            tq = tq + "," + GetaKey("careplanconditions").ToString.Trim + ")"
                            Try
                                Dim oAdapt As New OdbcCommand(tq, CarePlansConnection)
                                oAdapt.Transaction = CarePlansTrans
                                oAdapt.ExecuteNonQuery()
                            Catch ex As Exception
                                MsgBox("Unable to Insert into table careplanconditions item  " + ConditionsRay(i).Condition + " : " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Execution Failed")
                            End Try
                            Exit For
                        End If
                    Next
                End If
            Next
            If LinkedConditions(0).Condition <> "" Then
                For k = 0 To LinkedConditions.GetUpperBound(0)
                    ItemFound = False
                    Item_key = LinkedConditions(k).ConditionKey.ToString.Trim
                    For i = 0 To .ConditionList.CheckedItems.Count - 1
                        If LinkedConditions(k).Condition = .ConditionList.CheckedItems.Item(i) Then
                            ItemFound = True
                            Exit For
                        End If
                    Next
                    If Not ItemFound Then
                        tq = "Delete careplanconditions where condition_key =" + Item_key
                        Try
                            Dim oAdapt As New OdbcCommand(tq, CarePlansConnection)
                            oAdapt.Transaction = CarePlansTrans
                            oAdapt.ExecuteNonQuery()
                        Catch ex As Exception
                            MsgBox("Unable to delete from table careplanconditions item  " + LinkedConditions(k).Condition + " : " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Execution Failed")
                        End Try
                    End If
                Next
            End If

            '!' linked diseases
            'Public Structure struLDisease
            '    Public Title As String
            '    Public Type As String
            '    Public Icd9Key As Integer
            '    Public CarePlanKey As Integer
            '    Public CPDiseaseKey As Integer
            'End Structure
            'Public Structure struICD9
            '    Public Title As String
            '    Public Type As String
            '    Public ICD9key As Integer
            '    Public CarePlanLibKey As Integer
            '    Public LibICD9LinkKey As Integer
            'End Structure
            For k = 0 To .DiseaseList.CheckedItems.Count - 1
                ItemFound = False
                For i = 0 To LinkedDiseases.GetUpperBound(0)
                    If LinkedDiseases(i).Title = .DiseaseList.CheckedItems.Item(k) Then
                        ItemFound = True
                        Exit For
                    End If
                Next
                If Not ItemFound Then
                    For i = 0 To DiseaseRay.GetUpperBound(0)
                        If DiseaseRay(i).Title = .DiseaseList.CheckedItems.Item(k) Then
                            tq = "Insert into careplandiseases (title, type, icd9_key, careplan_key, cpdisease_key) values ("
                            tq = tq + DiseaseRay(i).Title + "," + DiseaseRay(i).Type + "," + DiseaseRay(i).ICD9key.ToString.Trim
                            tq = tq + "," + dsCarePlans.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(15).ToString.Trim
                            tq = tq + "," + GetaKey("careplandiseases").ToString.Trim + ")"
                            Try
                                Dim oAdapt As New OdbcCommand(tq, CarePlansConnection)
                                oAdapt.Transaction = CarePlansTrans
                                oAdapt.ExecuteNonQuery()
                            Catch ex As Exception
                                MsgBox("Unable to Insert into table careplandiseases item  " + DiseaseRay(i).Title + " : " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Execution Failed")
                            End Try
                            Exit For
                        End If
                    Next
                End If
            Next
            If LinkedDiseases(0).Title <> "" Then
                For k = 0 To LinkedDiseases.GetUpperBound(0)
                    ItemFound = False
                    Item_key = LinkedDiseases(k).CPDiseaseKey.ToString.Trim
                    For i = 0 To .DiseaseList.CheckedItems.Count - 1
                        If LinkedDiseases(k).Title = .DiseaseList.CheckedItems.Item(i) Then
                            ItemFound = True
                            Exit For
                        End If
                    Next
                    If Not ItemFound Then
                        tq = "Delete careplandiseases where cpdisease_key =" + Item_key
                        Try
                            Dim oAdapt As New OdbcCommand(tq, CarePlansConnection)
                            oAdapt.Transaction = CarePlansTrans
                            oAdapt.ExecuteNonQuery()
                        Catch ex As Exception
                            MsgBox("Unable to delete from table careplandiseases item  " + LinkedDiseases(k).Title + " : " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Execution Failed")
                        End Try
                    End If
                Next
            End If
            '!'linked planning items
            'Public Structure struLPlanning
            '    Public Need As String
            '    Public Goal As String
            '    Public CarePlanKey As Integer
            '    Public NCPPkey As Integer
            'End Structure
            '!'Planning items array
            'Public Structure struPlanning
            '    Public Need As String
            '    Public Goal As String
            '    Public CarePlanLibKey As Integer
            '    Public NCCPkey As Integer
            '    Public LibNPlanLinkKey As Integer
            'End Structure
            For k = 0 To .PlanningList.CheckedItems.Count - 1
                ItemFound = False
                For i = 0 To LinkedPlanningItems.GetUpperBound(0)
                    If LinkedPlanningItems(i).Need + Chr(9) + LinkedPlanningItems(i).Goal = .PlanningList.CheckedItems.Item(k) Then
                        ItemFound = True
                        Exit For
                    End If
                Next
                If Not ItemFound Then
                    For i = 0 To PlanningItemsRay.GetUpperBound(0)
                        If PlanningItemsRay(i).Need + Chr(9) + PlanningItemsRay(i).Goal = .PlanningList.CheckedItems.Item(k) Then
                            tq = "Insert into careplanplanningitems (need, goal, careplan_key, ncpp_key) values ("
                            tq = tq + PlanningItemsRay(i).Need + "," + PlanningItemsRay(i).Goal
                            tq = tq + "," + dsCarePlans.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(15).ToString.Trim
                            tq = tq + "," + GetaKey("careplanplanningitems").ToString.Trim + ")"
                            Try
                                Dim oAdapt As New OdbcCommand(tq, CarePlansConnection)
                                oAdapt.Transaction = CarePlansTrans
                                oAdapt.ExecuteNonQuery()
                            Catch ex As Exception
                                MsgBox("Unable to Insert into table careplanplanningitems item  " + PlanningItemsRay(i).Need.Trim + ", " + PlanningItemsRay(i).Goal.Trim + " : " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Execution Failed")
                            End Try
                            Exit For
                        End If
                    Next
                End If
            Next
            If LinkedPlanningItems(0).Need <> "" Then
                For k = 0 To LinkedPlanningItems.GetUpperBound(0)
                    ItemFound = False
                    Item_key = LinkedPlanningItems(k).NCPPkey.ToString.Trim
                    For i = 0 To .PlanningList.CheckedItems.Count - 1
                        If LinkedPlanningItems(k).Need + Chr(9) + LinkedPlanningItems(k).Goal = .PlanningList.CheckedItems.Item(i) Then
                            ItemFound = True
                            Exit For
                        End If
                    Next
                    If Not ItemFound Then
                        tq = "Delete careplanplanningitems where ncpp_key =" + Item_key
                        Try
                            Dim oAdapt As New OdbcCommand(tq, CarePlansConnection)
                            oAdapt.Transaction = CarePlansTrans
                            oAdapt.ExecuteNonQuery()
                        Catch ex As Exception
                            MsgBox("Unable to delete from table careplanplanningitems item  " + LinkedPlanningItems(k).Need.Trim + ", " + LinkedPlanningItems(k).Goal.Trim + " : " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Execution Failed")
                        End Try
                    End If
                Next
            End If
            '!'linked interventions
            'Public Structure struLInterv
            '    Public IntervType As String
            '    Public shortdesc As String
            '    Public linktype As String
            '    Public intervention As String
            '    Public intervention_code As Integer
            '    Public intervention_desc As String
            '    Public trainobj_linkkey As Integer
            '    Public so_instruct As String
            '    Public so_notes As String
            '    Public so_cyclemon As Integer
            '    Public so_cycleday As Integer
            '    Public signoff_cyclemon As Integer
            '    Public signoff_cycleday As Integer
            '    Public so_title As String
            '    Public so_resp_key As Integer
            '    Public so_discipline As String
            '    Public so_singoff As Integer
            '    Public medication As String
            '    Public dosage As String
            '    Public route As String
            '    Public frequency As String
            '    Public psychotrop As Boolean
            '    Public antidepress As Boolean
            '    Public seffects As String
            '    Public rx_notes As String
            '    Public devicetype As String
            '    Public domainn As String
            '    Public namenumber As String
            '    Public replaclife As String
            '    Public mainttype As String
            '    Public maintsched As String
            '    Public how2get1 As String
            '    Public careplan_key As Integer
            '    Public ninterv_key As Integer
            '    Public careplaninterv_key As Integer
            '    Public obj_key As Integer
            '    Public objno As String
            'End Structure
            '!'Interventions array
            'Public Structure struInterv
            '    Public intervtype As String
            '    Public shortdesc As String
            '    Public linktype As String
            '    Public intervention As String
            '    Public intervention_code As Integer
            '    Public intervention_desc As String
            '    Public trainobj_linkkey As String
            '    Public so_instruct As String
            '    Public so_notes As String
            '    Public so_cyclemon As Integer
            '    Public so_cycleday As Integer
            '    Public signoff_cyclemon As Integer
            '    Public signoff_cycleday As Integer
            '    Public so_title As String
            '    Public so_resp_key As Integer
            '    Public so_discipline As String
            '    Public so_signoff As Integer
            '    Public medication As String
            '    Public dosage As String
            '    Public route As String
            '    Public frequency As String
            '    Public psychotrop As Boolean
            '    Public antidepress As Boolean
            '    Public seffects As String
            '    Public rx_notes As String
            '    Public devicetype As String
            '    Public domainn As String
            '    Public namenumber As String
            '    Public replaclife As String
            '    Public mainttype As String
            '    Public maintsched As String
            '    Public how2get1 As String
            '    Public careplanlibkey As Integer
            '    Public NurseInterv_key As Integer
            '    Public libnintervlink_key As Integer
            '    Public objkey As Integer
            'End Structure
            For k = 0 To .IntervList.CheckedItems.Count - 1
                ItemFound = False
                For i = 0 To LinkedInterventions.GetUpperBound(0)
                    If LinkedInterventions(i).shortdesc + Chr(9) + LinkedInterventions(i).IntervType + Chr(9) + LinkedInterventions(i).linktype = .IntervList.CheckedItems.Item(k) Then
                        ItemFound = True
                        Exit For
                    End If
                Next
                If Not ItemFound Then
                    For i = 0 To InterventionRay.GetUpperBound(0)
                        If InterventionRay(i).shortdesc + Chr(9) + InterventionRay(i).intervtype + Chr(9) + InterventionRay(i).linktype = .IntervList.CheckedItems.Item(k) Then
                            tq = "Insert into careplaninterventions (IntervType, shortdesc, linktype, intervention, intervention_code, intervention_desc , trainobj_linkkey, so_instruct, so_notes, so_cyclemon, so_cycleday ,signoff_cyclemon ,signoff_cycleday ,so_title ,so_resp_key ,so_discipline ,so_singoff ,medication ,dosage ,route ,frequency ,psychotrop ,antidepress ,seffects ,rx_notes ,devicetype ,domainn ,namenumber ,replaclife ,mainttype ,maintsched ,how2get1 ,careplan_key ,ninterv_key ,obj_key ,careplaninterv_key  ) VALUES("
                            tq = tq + "'" + InterventionRay(i).intervtype + "'"
                            tq = tq + ",'" + InterventionRay(i).shortdesc + "'"
                            tq = tq + ",'" + InterventionRay(i).linktype + "'"
                            tq = tq + ",'" + InterventionRay(i).intervention + "'"
                            tq = tq + "," + InterventionRay(i).intervention_code.ToString.Trim
                            tq = tq + ",'" + InterventionRay(i).intervention_desc + "'"
                            tq = tq + "," + InterventionRay(i).trainobj_linkkey.ToString.Trim
                            tq = tq + ",'" + InterventionRay(i).so_instruct + "'"
                            tq = tq + ",'" + InterventionRay(i).so_notes + "'"
                            tq = tq + "," + InterventionRay(i).so_cyclemon.ToString.Trim
                            tq = tq + "," + InterventionRay(i).so_cycleday.ToString.Trim
                            tq = tq + "," + InterventionRay(i).signoff_cyclemon.ToString.Trim
                            tq = tq + "," + InterventionRay(i).signoff_cycleday.ToString.Trim
                            tq = tq + ",'" + InterventionRay(i).so_title + "'"
                            tq = tq + "," + InterventionRay(i).so_resp_key.ToString.Trim
                            tq = tq + ",'" + InterventionRay(i).so_discipline + "'"
                            tq = tq + "," + InterventionRay(i).so_signoff.ToString.Trim
                            tq = tq + ",'" + InterventionRay(i).medication + "'"
                            tq = tq + ",'" + InterventionRay(i).dosage + "'"
                            tq = tq + ",'" + InterventionRay(i).route + "'"
                            tq = tq + ",'" + InterventionRay(i).frequency + "'"
                            tq = tq + "," + IIf(InterventionRay(i).psychotrop, "1", "0") 'As Boolean
                            tq = tq + "," + IIf(InterventionRay(i).antidepress, "1", "0") 'As Boolean
                            tq = tq + ",'" + InterventionRay(i).seffects + "'"
                            tq = tq + ",'" + InterventionRay(i).rx_notes + "'"
                            tq = tq + ",'" + InterventionRay(i).devicetype + "'"
                            tq = tq + ",'" + InterventionRay(i).domainn + "'"
                            tq = tq + ",'" + InterventionRay(i).namenumber + "'"
                            tq = tq + ",'" + InterventionRay(i).replaclife + "'"
                            tq = tq + ",'" + InterventionRay(i).mainttype + "'"
                            tq = tq + ",'" + InterventionRay(i).maintsched + "'"
                            tq = tq + ",'" + InterventionRay(i).how2get1 + "'"
                            tq = tq + "," + dsCarePlans.Tables(0).Rows(.GSel1.DataGrid.CurrentRowIndex)(15).ToString.Trim
                            tq = tq + "," + InterventionRay(i).NurseInterv_key.ToString.Trim
                            tq = tq + "," + InterventionRay(i).objkey.ToString.Trim
                            tq = tq + "," + GetaKey("careplaninterventions").ToString.Trim + ")"
                            Try
                                Dim oAdapt As New OdbcCommand(tq, CarePlansConnection)
                                oAdapt.Transaction = CarePlansTrans
                                oAdapt.ExecuteNonQuery()
                            Catch ex As Exception
                                MsgBox("Unable to Insert into table careplaninterventions item  " + InterventionRay(i).shortdesc.Trim + ", " + InterventionRay(i).linktype.Trim + " : " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Execution Failed")
                            End Try
                            Exit For
                        End If
                    Next
                End If
            Next
            If LinkedInterventions(0).shortdesc <> "" Then
                For k = 0 To LinkedInterventions.GetUpperBound(0)
                    ItemFound = False
                    Item_key = LinkedInterventions(k).careplaninterv_key.ToString.Trim
                    For i = 0 To .IntervList.CheckedItems.Count - 1
                        If LinkedInterventions(k).shortdesc + Chr(9) + LinkedInterventions(k).IntervType + Chr(9) + LinkedInterventions(i).linktype = .IntervList.CheckedItems.Item(i) Then
                            ItemFound = True
                            Exit For
                        End If
                    Next
                    If Not ItemFound Then
                        tq = "Delete careplaninterventions where careplaninterv_key =" + Item_key
                        Try
                            Dim oAdapt As New OdbcCommand(tq, CarePlansConnection)
                            oAdapt.Transaction = CarePlansTrans
                            oAdapt.ExecuteNonQuery()
                        Catch ex As Exception
                            MsgBox("Unable to delete from table careplaninterventions item  " + LinkedInterventions(k).shortdesc + ", " + LinkedInterventions(k).linktype.Trim + " : " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Execution Failed")
                        End Try
                    End If
                Next
            End If
        End With 'oCarePlans

    End Sub

    Friend Sub ActionOn_Apply_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        Try
            oCarePlans.BindingContext(dsCarePlans.Tables("careplan")).EndCurrentEdit()
            daCarePlans.Update(dsCarePlans.Tables("careplan"))
        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        Try
            CarePlansTrans.Commit()
            CarePlansTransCommitted = True
        Catch ex As Exception
            MsgBox("Unable to save careplans changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        dsCarePlans.Tables("careplan").Rows(oCarePlans.GSel1.DataGrid.CurrentRowIndex).AcceptChanges()

        dropconn(CarePlansConnection)
        dsCarePlans.Clear()
        LoadNCPdata()
        LoadComponents()

    End Sub 'ActionOnApplyClick

    Friend Sub ActionOn_Ok_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        Try
            oCarePlans.BindingContext(dsCarePlans.Tables("careplan")).EndCurrentEdit()
            daCarePlans.Update(dsCarePlans.Tables("careplan"))
        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        Try
            CarePlansTrans.Commit()
            CarePlansTransCommitted = True
        Catch ex As Exception
            MsgBox("Unable to save careplans changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        dsCarePlans.Tables("careplan").Rows(oCarePlans.GSel1.DataGrid.CurrentRowIndex).AcceptChanges()

    End Sub 'ActionOnOkClick

    Friend Sub ActionOn_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        Canceling = True
        CarePlansTrans.Rollback()
        dsCarePlans.Clear()
        dsCarePlans.Dispose()
        dsCarePlans = Nothing
        daCarePlans.Dispose()
        daCarePlans = Nothing

    End Sub 'ActionOnCancelClick
    Private Sub Enabler(ByRef param As Boolean)

        With oCarePlans
            .Edit1.ReadOnly = Not param
            .Edit2.ReadOnly = Not param
            .Edit3.ReadOnly = Not param
            .Edit4.ReadOnly = Not param
            .Edit5.ReadOnly = Not param
            .Edit6.ReadOnly = Not param
            .ConditionList.Enabled = param
            .DiseaseList.Enabled = param
            .PlanningList.Enabled = param
            .IntervList.Enabled = param
            If param Then
                .Edit1.BackColor = ActiveBackColor
                .Edit1.ForeColor = ActiveForeColor
                .Edit2.BackColor = ActiveBackColor
                .Edit2.ForeColor = ActiveForeColor
                .Edit3.BackColor = ActiveBackColor
                .Edit3.ForeColor = ActiveForeColor
                .Edit4.BackColor = ActiveBackColor
                .Edit4.ForeColor = ActiveForeColor
                .Edit5.BackColor = ActiveBackColor
                .Edit5.ForeColor = ActiveForeColor
                .Edit6.BackColor = ActiveBackColor
                .Edit6.ForeColor = ActiveForeColor
            Else
                .Edit1.BackColor = DisabledBackColor
                .Edit1.ForeColor = DisabledForeColor
                .Edit2.BackColor = DisabledBackColor
                .Edit2.ForeColor = DisabledForeColor
                .Edit3.BackColor = DisabledBackColor
                .Edit3.ForeColor = DisabledForeColor
                .Edit4.BackColor = DisabledBackColor
                .Edit4.ForeColor = DisabledForeColor
                .Edit5.BackColor = DisabledBackColor
                .Edit5.ForeColor = DisabledForeColor
                .Edit6.BackColor = DisabledBackColor
                .Edit6.ForeColor = DisabledForeColor
            End If
            .StartDate.Enabled = param
            .EndDate.Enabled = param
            .CompDate.Enabled = param
            .Combo1.Enabled = param
        End With
    End Sub

    Private Sub GenObjSQL(ByRef mojo As Integer)
        Dim tranmodi As String
        If InterventionRay(mojo).linktype = "SO" Then
            CPObjKeys(mojo) = GetaKey("SERVOBJ")
            InterventionRay(mojo).objkey = CPObjKeys(mojo)
            tranmodi = "INSERT SERVOBJ (objective, notes, cyclemon, cycleday, title, resp_key, discipline, objsignoff, usetimeslips, objno, client_key, startdate, target, servobj_key) VALUES ('"
            tranmodi = tranmodi + InterventionRay(mojo).so_instruct.Trim.Replace("'", "''") + "','" + InterventionRay(mojo).so_notes.Trim.Replace("'", "''") + "'," + InterventionRay(mojo).so_cyclemon.ToString.Trim + "," + InterventionRay(mojo).so_cycleday.ToString.Trim + ",'"
            'tranmodi = tranmodi + strtran(Trim(interventionray(mojo, 8)), "'", "''") + "','" + strtran(Trim(interventionray(mojo, 9)), "'", "''") + "'," + LTrim(Str(interventionray(mojo, 10))) + "," + LTrim(Str(interventionray(mojo, 11))) + ",'"
            tranmodi = tranmodi + InterventionRay(mojo).so_title.Trim.Replace("'", "''") + "'," + InterventionRay(mojo).so_resp_key.ToString.Trim + ",'" + InterventionRay(mojo).so_discipline.Trim.Replace("'", "''") + "'," + InterventionRay(mojo).so_signoff.ToString.Trim
            'tranmodi = tranmodi + strtran(Trim(interventionray(mojo, 14)), "'", "''") + "'," + LTrim(Str(interventionray(mojo, 15))) + ",'" + strtran(Trim(interventionray(mojo, 16)), "'", "''") + "'," + LTrim(Str(interventionray(mojo, 17)))
            tranmodi = tranmodi + ",'1','" + CPObjNo(mojo).Trim.Replace("'", "''") + "'," + openclikey.ToString.Trim + ",'" + dsCarePlans.Tables(0).Rows(oCarePlans.GSel1.DataGrid.CurrentRowIndex)(1) + "','" + dsCarePlans.Tables(0).Rows(oCarePlans.GSel1.DataGrid.CurrentRowIndex)(2) + "',"
            'tranmodi = tranmodi + ",'1','" + strtran(Trim(thisform.cpobjno(mojo)), "'", "''") + "'," + LTrim(Str(openclikey)) + ",'" + thisform.gsel1.dataray(thisform.gsel1.list.ListIndex, 2) + "','" + thisform.gsel1.dataray(thisform.gsel1.list.ListIndex, 3) + "',"
            tranmodi = tranmodi + CPObjKeys(mojo).ToString.Trim + ")"
            'tranmodi = tranmodi + LTrim(Str(thisform.cpobjkeys(mojo))) + ")"
            'thisform.deferredupdatecount = thisform.deferredupdatecount + 1
            'dimension(thisform.deferredupdates(thisform.deferredupdatecount))
            'thisform.deferredupdates(thisform.deferredupdatecount) = tranmodi
            Try
                Dim oAdapt As New OdbcCommand(tranmodi, CarePlansConnection)
                oAdapt.Transaction = CarePlansTrans
                oAdapt.ExecuteNonQuery()
            Catch ex As Exception
                MsgBox("Unable to Insert into table servobj item  " + InterventionRay(mojo).shortdesc + " : " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Execution Failed")
            End Try
        ElseIf InterventionRay(mojo).linktype = "TO" Then
            CPObjKeys(mojo) = GetaKey("OBJECTIV")
            InterventionRay(mojo).objkey = CPObjKeys(mojo)
            Dim tq As String = "select chaintype, condition, criteria, criterilas, criterimon, criteriper, data, domainn, env_factor, eval_lastn, evalmethod, increase, indepyesno, objective, perflevel, perflevelcount, progmeasur, progsteps, progstepscount, strategy, "
            tq = tq + "taskanal, taskanalcount, totaltask from proglib where program_key= " + InterventionRay(mojo).trainobj_linkkey.Trim.Trim
            Try
                StuffCmd.CommandText = tq
                daStuff.SelectCommand = StuffCmd
                daStuff.Fill(dsStuff, "proglib")
            Catch ex As Exception
                MsgBox("Error: Unable to access problib table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select problib")
            End Try
            If dsStuff.Tables("proglib").Rows.Count > 0 Then
                ' 0. chaintype, 
                ' 1. condition, 
                ' 2. criteria, 
                ' 3. criterilas, 
                ' 4. criterimon, 
                ' 5. criteriper, 
                ' 6. Data, 
                ' 7. domainn, 
                ' 8. env_factor, 
                ' 9. eval_lastn, 
                '10. evalmethod, 
                '11. increase, 
                '12. indepyesno, 
                '13. objective, 
                '14. perflevel, 
                '15. perflevelcount, 
                '16. progmeasur, 
                '17. progsteps, 
                '18. progstepscount, 
                '19. strategy, 
                '20. taskanal, 
                '21. taskanalcount, 
                '22. totaltask 
                tranmodi = "INSERT OBJECTIV (chaintype, condition, criteria, criterilas, criterimon, criteriper, data, domainn, env_factor, eval_lastn, evalmethod, increase, indepyesno, objective, perflevel, perflevelcount, progmeasur, progsteps, "
                tranmodi = tranmodi + "progstepscount, strategy, taskanal, taskanalcount, totaltask, is_current, objno, progtitle, resp_key, startdate, target,client_key, obj_key, priority) VALUES("
                tranmodi = tranmodi + dsStuff.Tables("proglib").Rows(0)(0).ToString.Trim + ",'" + dsStuff.Tables("proglib").Rows(0)(1).trim.replace("'", "''") + "','" + dsStuff.Tables("proglib").Rows(0)(2).trim.replace("'", "''") + "'," + dsStuff.Tables("proglib").Rows(0)(3).ToString.Trim + ","
                tranmodi = tranmodi + dsStuff.Tables("proglib").Rows(0)(4).ToString.Trim + ",'"
                tranmodi = tranmodi + dsStuff.Tables("proglib").Rows(0)(5).trim.replace("'", "''") + "','" + dsStuff.Tables("proglib").Rows(0)(6).trim.replace("'", "''") + "','" + dsStuff.Tables("proglib").Rows(0)(7).trim.replace("'", "''") + "',"
                tranmodi = tranmodi + IIf(dsStuff.Tables("proglib").Rows(0)(8), "1", "0") + ","
                tranmodi = tranmodi + dsStuff.Tables("proglib").Rows(0)(9).ToString.Trim + ",'" + dsStuff.Tables("proglib").Rows(0)(10).trim.replace("'", "''") + "'," + IIf(dsStuff.Tables("proglib").Rows(0)(11), "1", "0") + "," + dsStuff.Tables("proglib").Rows(0)(12).ToString.Trim + ",'"
                tranmodi = tranmodi + dsStuff.Tables("proglib").Rows(0)(13).trim.replace("'", "''") + "','" + dsStuff.Tables("proglib").Rows(0)(14).trim.replace("'", "''") + "'," + dsStuff.Tables("proglib").Rows(0)(15).ToString.Trim + "," + dsStuff.Tables("proglib").Rows(0)(16).ToString.Trim
                tranmodi = tranmodi + ",'" + dsStuff.Tables("proglib").Rows(0)(17).trim.replace("'", "''") + "'," + dsStuff.Tables("proglib").Rows(0)(18).ToString.Trim + ",'" + dsStuff.Tables("proglib").Rows(0)(19).trim.replace("'", "''") + "','"
                tranmodi = tranmodi + dsStuff.Tables("proglib").Rows(0)(20).trim.replace("'", "''") + "',"
                tranmodi = tranmodi + dsStuff.Tables("proglib").Rows(0)(21).ToString.Trim + "," + IIf(dsStuff.Tables("proglib").Rows(0)(22), "1", "0") + ",1,'" + CPObjNo(mojo).Trim.Replace("'", "''") + "','" + InterventionRay(mojo).shortdesc.Trim.Replace("'", "''") + "',"
                tranmodi = tranmodi + dsCarePlans.Tables(0).Rows(oCarePlans.GSel1.DataGrid.CurrentRowIndex)(12).ToString.Trim + ",'" + dsCarePlans.Tables(0).Rows(oCarePlans.GSel1.DataGrid.CurrentRowIndex)(1).trim.replace("'", "''") + "','"
                tranmodi = tranmodi + dsCarePlans.Tables(0).Rows(oCarePlans.GSel1.DataGrid.CurrentRowIndex)(2).trim.replace("'", "''") + "',"
                tranmodi = tranmodi + openclikey.ToString.Trim + "," + CPObjKeys(mojo).ToString.Trim + ",1)"
                'thisform.deferredupdatecount = thisform.deferredupdatecount + 1
                'dimension(thisform.deferredupdates(thisform.deferredupdatecount))
                'thisform.deferredupdates(thisform.deferredupdatecount) = tranmodi
                Try
                    Dim oAdapt As New OdbcCommand(tranmodi, CarePlansConnection)
                    oAdapt.Transaction = CarePlansTrans
                    oAdapt.ExecuteNonQuery()
                Catch ex As Exception
                    MsgBox("Unable to Insert into table objectiv item  " + InterventionRay(mojo).shortdesc + " : " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Execution Failed")
                End Try
            Else
                MsgBox("The library item referenced by this Intervention " + InterventionRay(mojo).shortdesc + " could not be located.  The Training Objective " + CPObjNo(mojo).Trim + " was not created", MsgBoxStyle.Information + MsgBoxStyle.OkOnly, "Library Item not found")
            End If

        ElseIf InterventionRay(mojo).linktype = "AD" Then
            CPObjKeys(mojo) = GetaKey("ASSISDEV")
            InterventionRay(mojo).objkey = CPObjKeys(mojo)
            tranmodi = "INSERT ASSISDEV (devicetype, domainn, namenumber, replaclife, mainttype, maintsched, how2get1, client_key, assisdev_key) VALUES ('"
            tranmodi = tranmodi + InterventionRay(mojo).devicetype.Trim.Replace("'", "''") + "','" + InterventionRay(mojo).domainn.Trim.Replace("'", "''") + "','" + InterventionRay(mojo).namenumber.Trim.Replace("'", "''") + "','"
            tranmodi = tranmodi + InterventionRay(mojo).replaclife.Trim.Replace("'", "''") + "','" + InterventionRay(mojo).mainttype.Trim.Replace("'", "''") + "','" + InterventionRay(mojo).maintsched.Trim.Replace("'", "''") + "','"
            tranmodi = tranmodi + InterventionRay(mojo).how2get1.Trim.Replace("'", "''") + "'," + openclikey.ToString.Trim + "," + CPObjKeys(mojo).ToString.Trim + ")"
            Try
                Dim oAdapt As New OdbcCommand(tranmodi, CarePlansConnection)
                oAdapt.Transaction = CarePlansTrans
                oAdapt.ExecuteNonQuery()
            Catch ex As Exception
                MsgBox("Unable to Insert into table ASSISDEV item  " + InterventionRay(mojo).devicetype.Trim + " : " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Execution Failed")
            End Try
            'thisform.deferredupdatecount = thisform.deferredupdatecount + 1
            'dimension(thisform.deferredupdates(thisform.deferredupdatecount))
            'thisform.deferredupdates(thisform.deferredupdatecount) = tranmodi
        ElseIf InterventionRay(mojo).linktype = "Rx" Then
            CPObjKeys(mojo) = GetaKey("MEDS")
            InterventionRay(mojo).objkey = CPObjKeys(mojo)
            tranmodi = "INSERT MEDS (medicine, dosage, route, freq, psychotrop, antidepress, seffects, notes, client_key, reason4, meds_key) VALUES ('"
            tranmodi = tranmodi + InterventionRay(mojo).medication.Trim.Replace("'", "''") + "','" + InterventionRay(mojo).dosage.Trim.Replace("'", "''") + "','" + InterventionRay(mojo).route.Trim.Replace("'", "''") + "','"
            tranmodi = tranmodi + InterventionRay(mojo).frequency.Trim.Replace("'", "''") + "',"
            tranmodi = tranmodi + IIf(InterventionRay(mojo).psychotrop, "1", "0") + "," + IIf(InterventionRay(mojo).antidepress, "1", "0") + ",'" + InterventionRay(mojo).seffects.Trim.Replace("'", "''") + "','" + InterventionRay(mojo).rx_notes.Trim.Replace("'", "''") + "',"
            tranmodi = tranmodi + openclikey.ToString.Trim + ",'" + dsCarePlans.Tables(0).Rows(oCarePlans.GSel1.DataGrid.CurrentRowIndex)(0).trim.replace("'", "''") + "'," + CPObjKeys(mojo).ToString.Trim + ")"
            Try
                Dim oAdapt As New OdbcCommand(tranmodi, CarePlansConnection)
                oAdapt.Transaction = CarePlansTrans
                oAdapt.ExecuteNonQuery()
            Catch ex As Exception
                MsgBox("Unable to Insert into table MEDS item  " + InterventionRay(mojo).medication.Trim + " : " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Execution Failed")
            End Try
            'thisform.deferredupdatecount = thisform.deferredupdatecount + 1
            'dimension(thisform.deferredupdates(thisform.deferredupdatecount))
            'thisform.deferredupdates(thisform.deferredupdatecount) = tranmodi
        Else
            InterventionRay(mojo).objkey = -9
        End If

    End Sub

    Friend Sub ActionOnDisableSpellChkr(ByVal sender As Object, ByVal e As System.EventArgs)

        oCarePlans.btnSpellChkr.Enabled = False

    End Sub 'ActionOnDisableSpellChkr

    Friend Sub ActionOn_Edit6_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oCarePlans
            TextToCheck = .Edit6.Text
            ControlBeingChecked = .Edit6
            oCarePlans.btnSpellChkr.Enabled = True
        End With 'oCarePlans

    End Sub 'ActionOnEdit6_GotFocus

    Friend Sub ActionOn_Edit1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oCarePlans
            TextToCheck = .Edit1.Text
            ControlBeingChecked = .Edit1
            oCarePlans.btnSpellChkr.Enabled = True
        End With 'oCarePlans

    End Sub 'ActionOnEdit1_GotFocus

    Friend Sub ActionOn_Edit2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oCarePlans
            TextToCheck = .Edit2.Text
            ControlBeingChecked = .Edit2
            oCarePlans.btnSpellChkr.Enabled = True
        End With 'oCarePlans

    End Sub 'ActionOnEdit2_GotFocus

    Friend Sub ActionOn_Edit3_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oCarePlans
            TextToCheck = .Edit3.Text
            ControlBeingChecked = .Edit3
            oCarePlans.btnSpellChkr.Enabled = True
        End With 'oCarePlans

    End Sub 'ActionOnEdit3_GotFocus

    Friend Sub ActionOn_Edit4_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oCarePlans
            TextToCheck = .Edit4.Text
            ControlBeingChecked = .Edit4
            oCarePlans.btnSpellChkr.Enabled = True
        End With 'oCarePlans

    End Sub 'ActionOnEdit4_GotFocus

    Friend Sub ActionOn_Edit5_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oCarePlans
            TextToCheck = .Edit5.Text
            ControlBeingChecked = .Edit5
            oCarePlans.btnSpellChkr.Enabled = True
        End With 'oCarePlans

    End Sub 'ActionOnEdit5_GotFocus

End Class
