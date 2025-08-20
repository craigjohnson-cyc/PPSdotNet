Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection
Public Class cusBehaviorNursingCarePlanLib

    Friend WithEvents oMainForm As PPSDotNet.Form1
    Private oNursingCarePlanLib As cntNursingCarePlanLib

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


    Private StuffConnectionOpen As Boolean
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
    Private InLoad As Boolean = True
    Private InEdit As Boolean = False
    Private Canceling As Boolean = False

    Friend Structure struLinkedConditions
        Friend Title As String
        Friend CarePlanLibKey As Integer
        Friend Condition_key As Integer
        Friend LibCondLink_key As Integer
    End Structure

    Friend Structure struLinkedDiseases
        Friend Title As String
        Friend CarePlanLibKey As Integer
        Friend ICD9_key As Integer
        Friend LibICD9Link_key As Integer

    End Structure

    Friend Structure struLinkedInterventions
        Friend ShortDesc As String
        Friend IntervType As String
        Friend LinkType As String
        Friend CarePlanLibKey As Integer
        Friend NurseInterv_key As Integer
        Friend LibNIntervLink_key As Integer

    End Structure

    Friend Structure struLinkedPlanningItems
        Friend Need As String
        Friend Goals As String
        Friend CarePlanLibKey As Integer
        Friend NCPP_key As Integer
        Friend LibNPlanLink_key As Integer

    End Structure

    Friend Structure struConditions
        Friend Condition As String
        Friend Condition_key As Integer
        Friend ConditionApplicable As Boolean

    End Structure

    Friend Structure struDiseases
        Friend Title As String
        Friend ICD9_key As Integer
        Friend DiseaseApplicable As Boolean

    End Structure

    Friend Structure struInterventions
        Friend ShortDesc As String
        Friend IntervType As String
        Friend LinkType As String
        Friend NurseInterv_key As Integer

    End Structure

    Friend Structure struPlanningItems
        Friend Need As String
        Friend Goals As String
        Friend ncpp_key As Integer

    End Structure

    Private LinkedConditions() As struLinkedConditions
    Private LinkedDiseases() As struLinkedDiseases
    Private LinkedInterventions() As struLinkedInterventions
    Private ConditionsRay() As struConditions
    Private DiseaseRay() As struDiseases
    Private InterventionRay(0) As struInterventions
    Private PlanningItemsRay(0) As struPlanningItems
    Private LinkedPlanningItems(0) As struLinkedPlanningItems
    Private AllStaffTable As New DataTable
    Private InInit As Boolean
    Private lFirstTime As Boolean = True

    Friend Sub ActionOnNursingCarePlanLib_Load(ByRef oCtrl As cntNursingCarePlanLib, ByRef oForm As PPSDotNet.Form1)

        oNursingCarePlanLib = oCtrl
        oMainForm = oForm

        If lFirstTime Then
            lFirstTime = False
            ' Bind the various container controls 
            ' to procedures of this class
            '------------------------------------
            PerformLogicBindings()

            GetCarePlanData()
            LoadComponents()
            FormatContainer()
        Else
            StartCarePlansTransaction()
        End If


    End Sub 'ActionOnNursingCarePlanLib_Load

    Private Sub FormatContainer()

        With oNursingCarePlanLib
            .Visible = False

            .Text = ReferToCP + " Library"
            If FromCarePlan Then
                'thisform.WindowType = 1
                'thisform.gsel1.hasinsert=.f.
                'thisform.gsel1.hasedit=.f.
                'thisform.gsel1.hasdelete=.f.
                'thisform.formok.Caption = "Select"
                'thisform.formApply.Enabled=.f.
                'thisform.formapply.Visible=.f.
                'thisform.gsel1.binsert.visible=.f.
                'thisform.gsel1.bedit.visible=.f.
                'thisform.gsel1.bdelete.visible=.f.
                'If thisform.gsel1.rowcount < 1 Then
                '   thisform.formok.Enabled=.f.
                'End If
            End If

            CarePlansTransCommitted = True

            CanInsertCarePlans = permitted("careplanlib", "Insert")
            CanEditCarePlans = permitted("careplanlib", "Update")
            CanDeleteCarePlans = permitted("careplanlib", "Delete")

            '0. careplanname, 
            '1. subjectivedata, 
            '2. objectivedata, 
            '3. etiology, 
            '4. diagnosis, 
            '5. evaluation, 
            '6. careplanlib_key 
            .Gsel1.DataGrid.DataSource = dsCarePlans
            .Gsel1.DataGrid.DataMember = "CarePlans"
            Dim ts1 As New DataGridTableStyle
            ts1.MappingName = "CarePlans"
            Dim myDataCol As New DataGridTextBoxColumn
            With ts1.GridColumnStyles
                ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(0)
                    .HeaderText = "Care Plan"
                    .MappingName = "careplanname"
                    .Width = 0.97 * oNursingCarePlanLib.Gsel1.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts1.GridColumnStyles.Add(myDataCol)
                oNursingCarePlanLib.Gsel1.DataGrid.TableStyles.Add(ts1)
            End With
            .Gsel1.DataGrid.CaptionVisible = False
            .Gsel1.gInsert.Enabled = CanInsertCarePlans
            .Gsel1.gEdit.Enabled = CanEditCarePlans
            .Gsel1.gDelete.Enabled = CanDeleteCarePlans
            .Gsel1.gInsert.Visible = True
            .Gsel1.gEdit.Visible = True
            .Gsel1.gDelete.Visible = True
            .Gsel1.gOK.Visible = False
            .Gsel1.gCancel.Visible = False
            .Gsel1.DataGrid.ReadOnly = True
            .Gsel1.DataGrid.AllowNavigation = True

            '0. careplanname, 
            .Edit1.DataBindings.Add("Text", dsCarePlans, "CarePlans.subjectivedata") '1. subjectivedata, 
            .Edit2.DataBindings.Add("Text", dsCarePlans, "CarePlans.objectivedata") '2. objectivedata, 
            .Edit3.DataBindings.Add("Text", dsCarePlans, "CarePlans.etiology") '3. etiology, 
            .Edit4.DataBindings.Add("Text", dsCarePlans, "CarePlans.diagnosis") '4. diagnosis, 
            .Edit5.DataBindings.Add("Text", dsCarePlans, "CarePlans.evaluation") '5. evaluation, 
            '6. careplanlib_key 
            If FromCarePlan Then
                .Gsel1.gInsert.Visible = False
                .Gsel1.gEdit.Visible = False
                .Gsel1.gDelete.Visible = False
                .btnSpellChkr.Visible = False
                .btnApply.Visible = False
                .btnOK.Text = "Select"
            End If
        End With 'oNursingCarePlanLib

        CPemabler(False)

    End Sub
    Private Sub StartCarePlansTransaction()
        GetCarePlansConnection()
        CarePlansTrans = CarePlansConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        CarePlansCmd.Transaction = CarePlansTrans
        CarePlansTransCommitted = False
    End Sub
    Private Sub GetCarePlanData()
        If CarePlansTransCommitted Then
            StartCarePlansTransaction()
        End If
        Dim tq As String = "Select careplanname, subjectivedata, objectivedata, etiology, diagnosis, evaluation, careplanlib_key from careplanlib order by careplanname"
        '0. careplanname, 
        '1. subjectivedata, 
        '2. objectivedata, 
        '3. etiology, 
        '4. diagnosis, 
        '5. evaluation, 
        '6. careplanlib_key 
        Try
            CarePlansCmd.CommandText = tq
            daCarePlans.SelectCommand = CarePlansCmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daCarePlans)
            daCarePlans.Fill(dsCarePlans, "CarePlans")
            Try
                daCarePlans.InsertCommand = cb.GetInsertCommand()
            Catch ex2 As Exception
                MsgBox("Unable to create Insert Command - CarePlans :" + ex2.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            Try
                daCarePlans.UpdateCommand = cb.GetUpdateCommand
            Catch ex2 As Exception
                MsgBox("Unable to create Update Command - CarePlans :" + ex2.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            Try
                daCarePlans.DeleteCommand = cb.GetDeleteCommand
            Catch ex2 As Exception
                MsgBox("Unable to create Delete Command - CarePlans :" + ex2.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try

        Catch ex As Exception
            MsgBox("Error: Unable to access CarePlanLib table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select CarePlanLib")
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

    Private Sub LoadComponents()
        If Not StuffConnectionOpen Then
            GetStuffConnection()
            StuffConnectionOpen = True
        Else
            dsStuff.Clear()
        End If
        '!'
        '!' Load linked conditions
        '!'
        Dim tq As String = "Select conditionslib.condition as title, careplanlibkey, libcondlink.condition_key, libcondlink_key from libcondlink join conditionslib on conditionslib.condition_key = libcondlink.condition_key where careplanlibkey="
        tq = tq + dsCarePlans.Tables(0).Rows(IIf(oNursingCarePlanLib.Gsel1.DataGrid.CurrentRowIndex >= 0, _
                                                 oNursingCarePlanLib.Gsel1.DataGrid.CurrentRowIndex, _
                                                 0) _
                                             )(6).ToString.Trim
        '0. conditionslib.condition as title, 
        '1. careplanlibkey, 
        '2. libcondlink.condition_key, 
        '3. libcondlink_key()
        Try
            StuffCmd.CommandText = tq
            daStuff.SelectCommand = StuffCmd
            daStuff.Fill(dsStuff, "lconditions")
            If dsStuff.Tables("lconditions").Rows.Count > 0 Then
                ReDim LinkedConditions(dsStuff.Tables("lconditions").Rows.Count - 1)
                Dim z As Integer = 0
                Dim TableRow As DataRow
                For Each TableRow In dsStuff.Tables("lconditions").Rows
                    LinkedConditions(z).Title = TableRow("title").trim
                    LinkedConditions(z).CarePlanLibKey = TableRow("careplanlibkey")
                    LinkedConditions(z).Condition_key = TableRow("condition_key")
                    LinkedConditions(z).LibCondLink_key = TableRow("libcondlink_key")
                    z = z + 1
                Next
            Else
                ReDim LinkedConditions(0)
                LinkedConditions(0).Title = ""
                LinkedConditions(0).CarePlanLibKey = -9
                LinkedConditions(0).Condition_key = -9
                LinkedConditions(0).LibCondLink_key = -9
            End If
        Catch ex As Exception
            MsgBox("Error: Unable to access libcondlink table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select libcondlink")
            ReDim LinkedConditions(0)
            LinkedConditions(0).Title = ""
            LinkedConditions(0).CarePlanLibKey = -9
            LinkedConditions(0).Condition_key = -9
            LinkedConditions(0).LibCondLink_key = -9
        End Try
        '!'
        '!' Load linked diseases
        '!'
        tq = "Select icd9.title as title, careplanlibkey, libicd9link.icd9_key, libicd9link_key from libicd9link join icd9 on icd9.icd9_key = libicd9link.icd9_key where careplanlibkey="
        tq = tq + dsCarePlans.Tables(0).Rows(IIf(oNursingCarePlanLib.Gsel1.DataGrid.CurrentRowIndex >= 0, _
                                                 oNursingCarePlanLib.Gsel1.DataGrid.CurrentRowIndex, _
                                                 0) _
                                             )(6).ToString.Trim
        '0. icd9.title as title, 
        '1. careplanlibkey, 
        '2. libicd9link.icd9_key, 
        '3. libicd9link_key()

        Try
            StuffCmd.CommandText = tq
            daStuff.SelectCommand = StuffCmd
            daStuff.Fill(dsStuff, "lDiseases")
            If dsStuff.Tables("lDiseases").Rows.Count > 0 Then
                ReDim LinkedDiseases(dsStuff.Tables("lDiseases").Rows.Count - 1)
                Dim z As Integer = 0
                Dim TableRow As DataRow
                For Each TableRow In dsStuff.Tables("lDiseases").Rows
                    LinkedDiseases(z).Title = TableRow("title").trim
                    LinkedDiseases(z).CarePlanLibKey = TableRow("careplanlibkey")
                    LinkedDiseases(z).ICD9_key = TableRow("icd9_key")
                    LinkedDiseases(z).LibICD9Link_key = TableRow("libicd9link_key")
                    z = z + 1
                Next
            Else
                ReDim LinkedDiseases(0)
                LinkedDiseases(0).Title = ""
                LinkedDiseases(0).CarePlanLibKey = -9
                LinkedDiseases(0).ICD9_key = -9
                LinkedDiseases(0).LibICD9Link_key = -9
            End If
        Catch ex As Exception
            MsgBox("Error: Unable to access libicd9link table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select libicd9link")
            ReDim LinkedDiseases(0)
            LinkedDiseases(0).Title = ""
            LinkedDiseases(0).CarePlanLibKey = -9
            LinkedDiseases(0).ICD9_key = -9
            LinkedDiseases(0).LibICD9Link_key = -9
        End Try
        '!'
        '!' Load linked interventions
        '!'
        tq = "Select nurseintervlib.shortdesc, nurseintervlib.intervtype, nurseintervlib.linktype, careplanlibkey, libnintervlink.nurseinterv_key, libnintervlink_key from libnintervlink join nurseintervlib on nurseintervlib.nurseinterv_key "
        tq = tq + " = libnintervlink.nurseinterv_key where careplanlibkey="
        tq = tq + dsCarePlans.Tables(0).Rows(IIf(oNursingCarePlanLib.Gsel1.DataGrid.CurrentRowIndex >= 0, _
                                                 oNursingCarePlanLib.Gsel1.DataGrid.CurrentRowIndex, _
                                                 0) _
                                             )(6).ToString.Trim
        '0. nurseintervlib.shortdesc, 
        '1. nurseintervlib.intervtype, 
        '2. nurseintervlib.linktype, 
        '3. careplanlibkey, 
        '4. libnintervlink.nurseinterv_key, 
        '5. libnintervlink_key()
        Try
            StuffCmd.CommandText = tq
            daStuff.SelectCommand = StuffCmd
            daStuff.Fill(dsStuff, "lInterventions")
            If dsStuff.Tables("lInterventions").Rows.Count > 0 Then
                ReDim LinkedInterventions(dsStuff.Tables("lInterventions").Rows.Count - 1)
                Dim z As Integer = 0
                Dim TableRow As DataRow
                For Each TableRow In dsStuff.Tables("lInterventions").Rows
                    LinkedInterventions(z).ShortDesc = TableRow("shortdesc")
                    LinkedInterventions(z).IntervType = TableRow("intervtype")
                    LinkedInterventions(z).LinkType = TableRow("linktype")
                    LinkedInterventions(z).CarePlanLibKey = TableRow("careplanlibkey")
                    LinkedInterventions(z).NurseInterv_key = TableRow("nurseinterv_key")
                    LinkedInterventions(z).LibNIntervLink_key = TableRow("libnintervlink_key")
                    z = z + 1
                Next
            Else
                ReDim LinkedInterventions(0)
                LinkedInterventions(0).ShortDesc = ""
                LinkedInterventions(0).IntervType = ""
                LinkedInterventions(0).LinkType = ""
                LinkedInterventions(0).CarePlanLibKey = -9
                LinkedInterventions(0).NurseInterv_key = -9
                LinkedInterventions(0).LibNIntervLink_key = -9
            End If
        Catch ex As Exception
            MsgBox("Error: Unable to access libnintervlink table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select libnintervlink")
            ReDim LinkedInterventions(0)
            LinkedInterventions(0).ShortDesc = ""
            LinkedInterventions(0).IntervType = ""
            LinkedInterventions(0).LinkType = ""
            LinkedInterventions(0).CarePlanLibKey = -9
            LinkedInterventions(0).NurseInterv_key = -9
            LinkedInterventions(0).LibNIntervLink_key = -9
        End Try
        '!'
        '!' Load linked planning items
        '!'
        tq = "Select ncpplanninglib.need, ncpplanninglib.goals, careplanlibkey, libnplanlink.ncpp_key, libnplanlink_key from libnplanlink join ncpplanninglib on ncpplanninglib.ncpp_key = libnplanlink.ncpp_key "
        tq = tq + "where careplanlibkey=" + dsCarePlans.Tables(0).Rows(IIf(oNursingCarePlanLib.Gsel1.DataGrid.CurrentRowIndex >= 0, _
                                                                           oNursingCarePlanLib.Gsel1.DataGrid.CurrentRowIndex, _
                                                                           0) _
                                                                       )(6).ToString.Trim
        '0.ncpplanninglib.need, 
        '1.ncpplanninglib.goals, 
        '2.careplanlibkey, 
        '3.libnplanlink.ncpp_key, 
        '4.libnplanlink_key()
        Try
            StuffCmd.CommandText = tq
            daStuff.SelectCommand = StuffCmd
            daStuff.Fill(dsStuff, "lplanningitems")
            If dsStuff.Tables("lplanningitems").Rows.Count > 0 Then
                ReDim LinkedPlanningItems(dsStuff.Tables("lplanningitems").Rows.Count - 1)
                Dim z As Integer = 0
                Dim TableRow As DataRow
                For Each TableRow In dsStuff.Tables("lplanningitems").Rows
                    LinkedPlanningItems(z).Need = TableRow("need")
                    LinkedPlanningItems(z).Goals = TableRow("goals")
                    LinkedPlanningItems(z).CarePlanLibKey = TableRow("careplanlibkey")
                    LinkedPlanningItems(z).NCPP_key = TableRow("ncpp_key")
                    LinkedPlanningItems(z).LibNPlanLink_key = TableRow("libnplanlink_key")
                    z = z + 1
                Next
            Else
                ReDim LinkedPlanningItems(0)
                LinkedPlanningItems(0).Need = ""
                LinkedPlanningItems(0).Goals = ""
                LinkedPlanningItems(0).CarePlanLibKey = -9
                LinkedPlanningItems(0).NCPP_key = -9
                LinkedPlanningItems(0).LibNPlanLink_key = -9
            End If
        Catch ex As Exception
            MsgBox("Error: Unable to access libnintervlink table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select libnintervlink")
            ReDim LinkedPlanningItems(0)
            LinkedPlanningItems(0).Need = ""
            LinkedPlanningItems(0).Goals = ""
            LinkedPlanningItems(0).CarePlanLibKey = -9
            LinkedPlanningItems(0).NCPP_key = -9
            LinkedPlanningItems(0).LibNPlanLink_key = -9
        End Try

        '!'
        '!' Load conditions array
        '!'
        tq = "select condition, condition_key from conditionslib where condtype='Condition' order by condition"
        '0. condition, 
        '1. condition_key()
        Try
            StuffCmd.CommandText = tq
            daStuff.SelectCommand = StuffCmd
            daStuff.Fill(dsStuff, "conditions")
            If dsStuff.Tables("conditions").Rows.Count > 0 Then
                ReDim ConditionsRay(dsStuff.Tables("conditions").Rows.Count - 1)
                Dim z As Integer = 0
                Dim TableRow As DataRow
                For Each TableRow In dsStuff.Tables("conditions").Rows
                    ConditionsRay(z).Condition = TableRow("condition").trim
                    ConditionsRay(z).Condition_key = TableRow("condition_key")
                    ConditionsRay(z).ConditionApplicable = "False"
                    z = z + 1
                Next
            Else
                ReDim ConditionsRay(0)
                ConditionsRay(0).Condition = ""
                ConditionsRay(0).Condition_key = -1
                ConditionsRay(0).ConditionApplicable = "False"
            End If
        Catch ex As Exception
            MsgBox("Error: Unable to access conditionslib table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select conditionslib")
            ReDim ConditionsRay(0)
            ConditionsRay(0).Condition = ""
            ConditionsRay(0).Condition_key = -1
            ConditionsRay(0).ConditionApplicable = "False"
        End Try
        '!'
        '!' Load the Disease array
        '!'
        tq = "select title, icd9_key from icd9 order by title"
        '0. title, 
        '1. icd9_key()
        Try
            StuffCmd.CommandText = tq
            daStuff.SelectCommand = StuffCmd
            daStuff.Fill(dsStuff, "disease")
            If dsStuff.Tables("disease").Rows.Count > 0 Then
                ReDim DiseaseRay(dsStuff.Tables("disease").Rows.Count - 1)
                Dim z As Integer = 0
                Dim TableRow As DataRow
                For Each TableRow In dsStuff.Tables("disease").Rows
                    DiseaseRay(z).Title = TableRow("title").trim
                    DiseaseRay(z).ICD9_key = TableRow("icd9_key")
                    DiseaseRay(z).DiseaseApplicable = "False"
                    z = z + 1
                Next
            Else
                ReDim DiseaseRay(0)
                DiseaseRay(0).Title = ""
                DiseaseRay(0).ICD9_key = -1
                DiseaseRay(0).DiseaseApplicable = "False"
            End If
        Catch ex As Exception
            MsgBox("Error: Unable to access icd9 table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select icd9")
            ReDim DiseaseRay(0)
            DiseaseRay(0).Title = ""
            DiseaseRay(0).ICD9_key = -1
            DiseaseRay(0).DiseaseApplicable = "False"
        End Try
        '!'
        '!' Load Interventions array
        '!'
        tq = "Select shortdesc, intervtype, linktype, nurseinterv_key from nurseintervlib order by shortdesc"
        '0. shortdesc, 
        '1. intervtype, 
        '2. linktype, 
        '3. nurseinterv_key()
        Try
            StuffCmd.CommandText = tq
            daStuff.SelectCommand = StuffCmd
            daStuff.Fill(dsStuff, "interventions")
            If dsStuff.Tables("interventions").Rows.Count > 0 Then
                ReDim InterventionRay(dsStuff.Tables("interventions").Rows.Count - 1)
                Dim z As Integer = 0
                Dim TableRow As DataRow
                For Each TableRow In dsStuff.Tables("interventions").Rows
                    InterventionRay(z).ShortDesc = TableRow("shortdesc")
                    InterventionRay(z).IntervType = TableRow("intervtype")
                    InterventionRay(z).LinkType = TableRow("linktype")
                    InterventionRay(z).NurseInterv_key = TableRow("nurseinterv_key")
                    z = z + 1
                Next
            Else
                ReDim InterventionRay(0)
                InterventionRay(0).ShortDesc = ""
                InterventionRay(0).IntervType = ""
                InterventionRay(0).LinkType = ""
                InterventionRay(0).NurseInterv_key = -9
            End If
        Catch ex As Exception
            MsgBox("Error: Unable to access nurseintervlib table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select nurseintervlib")
            ReDim InterventionRay(0)
            InterventionRay(0).ShortDesc = ""
            InterventionRay(0).IntervType = ""
            InterventionRay(0).LinkType = ""
            InterventionRay(0).NurseInterv_key = -9
        End Try
        '!'
        '!' Load Planning items array
        '!'
        tq = "Select need, goals, ncpp_key from ncpplanninglib order by need"
        '0. need, 
        '1. goals, 
        '2. ncpp_key 
        Try
            StuffCmd.CommandText = tq
            daStuff.SelectCommand = StuffCmd
            daStuff.Fill(dsStuff, "planningitemss")
            If dsStuff.Tables("planningitemss").Rows.Count > 0 Then
                ReDim PlanningItemsRay(dsStuff.Tables("planningitemss").Rows.Count - 1)
                Dim z As Integer = 0
                Dim TableRow As DataRow
                For Each TableRow In dsStuff.Tables("planningitemss").Rows
                    PlanningItemsRay(z).Need = TableRow("need")
                    PlanningItemsRay(z).Goals = TableRow("goals")
                    PlanningItemsRay(z).Goals = TableRow("ncpp_key")
                    z = z + 1
                Next
            Else
                ReDim PlanningItemsRay(0)
                PlanningItemsRay(0).Need = ""
                PlanningItemsRay(0).Goals = ""
                PlanningItemsRay(0).ncpp_key = -9
            End If
        Catch ex As Exception
            MsgBox("Error: Unable to access ncpplanninglib table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select ncpplanninglib")
            ReDim PlanningItemsRay(0)
            PlanningItemsRay(0).Need = ""
            PlanningItemsRay(0).Goals = ""
            PlanningItemsRay(0).ncpp_key = -9
        End Try

        'dimension thisform.conditionsray2[alen(thisform.conditionsray,1),alen(thisform.conditionsray,2)]
        '        acopy(thisform.conditionsray, thisform.conditionsray2)
        'dimension thisform.diseaseray2[alen(thisform.diseaseray,1),alen(thisform.diseaseray,2)]
        '        acopy(thisform.diseaseray, thisform.diseaseray2)
        'dimension thisform.interventionray2[alen(thisform.interventionray,1),alen(thisform.interventionray,2)]
        '        acopy(thisform.interventionray, thisform.interventionray2)
        'dimension thisform.planningitemsray2[alen(thisform.planningitemsray,1),alen(thisform.planningitemsray,2)]
        '        acopy(thisform.planningitemsray, thisform.planningitemsray2)
        '        If this.rowcount > 0 Then
        '            For z = 1 To alen(thisform.linkedconditions, 1)
        '                For y = alen(thisform.conditionsray2, 1) To 1 Step -1
        '      if thisform.linkedconditions[z,3]=thisform.conditionsray2[y,2]
        '                        If y = 1 Then
        '          thisform.conditionsray2[y,1]=""
        '          thisform.conditionsray2[y,2]=-9
        '          thisform.conditionsray2[y,3]=-9
        '                        Else
        '                            adel(thisform.conditionsray2, y)
        '          dimension thisform.conditionsray2[max(1,alen(thisform.conditionsray2,1)-1),max(1,alen(thisform.conditionsray2,2))]
        '                            thisform.pageframe1.page2.list1.Requery()
        '                        End If
        '       exit
        '                    End If
        '                Next
        '            Next
        '            asort(thisform.linkedconditions, 1)
        '            For z = 1 To alen(thisform.linkeddiseases, 1)
        '                For y = alen(thisform.diseaseray2, 1) To 1 Step -1
        '      if thisform.linkeddiseases[z,3]=thisform.diseaseray2[y,2]
        '                        If y = 1 Then
        '          thisform.diseaseray2[y,1]=""
        '          thisform.diseaseray2[y,2]=-9
        '          thisform.diseaseray2[y,3]=-9
        '                        Else
        '                            adel(thisform.diseaseray2, y)
        '          dimension thisform.diseaseray2[max(1,alen(thisform.diseaseray2,1)-1),max(1,alen(thisform.diseaseray2,2))]
        '                            thisform.pageframe1.page2.list2.Requery()
        '                        End If
        '        exit
        '                    End If
        '                Next
        '            Next
        '            asort(thisform.linkeddiseases, 1)
        '            For z = 1 To alen(thisform.linkedinterventions, 1)
        '                For y = alen(thisform.interventionray2, 1) To 1 Step -1
        '      if thisform.linkedinterventions[z,5]=thisform.interventionray2[y,4]
        '                        If y = 1 Then
        '          thisform.interventionray2[1,1]=""
        '          thisform.interventionray2[1,2]=""
        '          thisform.interventionray2[1,3]=""
        '          thisform.interventionray2[1,4]=-9
        '                        Else
        '                            adel(thisform.interventionray2, y)
        '          dimension thisform.interventionray2[max(1,alen(thisform.interventionray2,1)-1),max(1,alen(thisform.interventionray2,2))]
        '                            thisform.pageframe1.page5.list1.requery()
        '                        End If
        '        exit
        '                    End If
        '                Next
        '            Next
        '            asort(thisform.linkedinterventions, 1)
        '            For z = 1 To alen(thisform.linkedplanningitems, 1)
        '                For y = alen(thisform.planningitemsray2, 1) To 1 Step -1
        '      if thisform.linkedplanningitems[z,4]=thisform.planningitemsray2[y,3]
        '                        If y = 1 Then
        '          thisform.planningitemsray2[1,1]=""
        '          thisform.planningitemsray2[1,2]=""
        '          thisform.planningitemsray2[1,3]=-9
        '                        Else
        '                            adel(thisform.planningitemsray2, y)
        '          dimension thisform.planningitemsray2[max(1,alen(thisform.planningitemsray2,1)-1),max(1,alen(thisform.planningitemsray2,2))]
        '                            thisform.pageframe1.page3.list1.requery()
        '                        End If
        '        exit
        '                    End If
        '                Next
        '            Next
        '            asort(thisform.linkedplanningitems, 1)

        With oNursingCarePlanLib
            'LinkedConditions(0, 3)                 ConditionsRay(0, 2)
            Dim k, i As Integer
            Dim ItemFound As Boolean
            Dim Item As String
            .List1.Items.Clear()
            For k = 0 To ConditionsRay.GetUpperBound(0)
                ItemFound = False
                Item = ConditionsRay(k).Condition
                For i = 0 To LinkedConditions.GetUpperBound(0)
                    If LinkedConditions(i).Title.Trim = ConditionsRay(k).Condition.Trim Then
                        ItemFound = True
                        Exit For
                    End If
                Next
                If Not ItemFound Then
                    '.List1.Items.Add(ConditionsRay(k, 0))
                    .List1.Items.Add(Item, False)
                Else
                    .List1.Items.Add(Item, True)
                End If
            Next

            'LinkedDiseases(0, 3)                   DiseaseRay(0, 2) 
            .List3.Items.Clear()
            For k = 0 To DiseaseRay.GetUpperBound(0)
                ItemFound = False
                Item = DiseaseRay(k).Title
                For i = 0 To LinkedDiseases.GetUpperBound(0)
                    If LinkedDiseases(i).Title.Trim = DiseaseRay(k).Title.Trim Then
                        ItemFound = True
                        Exit For
                    End If
                Next
                If ItemFound Then
                    .List3.Items.Add(Item, True)
                Else
                    .List3.Items.Add(Item, False)
                End If
            Next

            'LinkedInterventions(0, 5)              InterventionRay(0, 3)
            .ListBox3.Items.Clear()
            For k = 0 To InterventionRay.GetUpperBound(0)
                ItemFound = False
                Item = InterventionRay(k).ShortDesc.Trim + Chr(9) + InterventionRay(k).IntervType.Trim + Chr(9) + InterventionRay(k).LinkType.Trim
                For i = 0 To LinkedInterventions.GetUpperBound(0)
                    If LinkedInterventions(i).ShortDesc.Trim = InterventionRay(k).ShortDesc.Trim Then
                        ItemFound = True
                        Exit For
                    End If
                Next
                If ItemFound Then
                    .ListBox3.Items.Add(Item, True)
                Else
                    .ListBox3.Items.Add(Item, False)
                End If
            Next

            'LinkedPlanningItems(0, 4)              PlanningItemsRay(0, 2)
            .ListBox2.Items.Clear()
            For k = 0 To PlanningItemsRay.GetUpperBound(0)
                ItemFound = False
                Item = PlanningItemsRay(k).Need.Trim + Chr(9) + PlanningItemsRay(k).Goals.Trim
                For i = 0 To LinkedPlanningItems.GetUpperBound(0)
                    If LinkedPlanningItems(i).Need.Trim = PlanningItemsRay(k).Need.Trim Then
                        ItemFound = True
                        Exit For
                    End If
                Next
                If ItemFound Then
                    .ListBox2.Items.Add(Item, True)
                Else
                    .ListBox2.Items.Add(Item, False)
                End If
            Next
        End With 'oNursingCarePlanLib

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

    Private Sub CPemabler(ByRef param As Boolean)
        With oNursingCarePlanLib
            .Edit1.ReadOnly = Not param
            .Edit2.ReadOnly = Not param
            .Edit3.ReadOnly = Not param
            .Edit4.ReadOnly = Not param
            .Edit5.ReadOnly = Not param
            .List1.Enabled = param
            .List3.Enabled = param
            .ListBox2.Enabled = param
            .ListBox3.Enabled = param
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
            End If
        End With 'oNursingCarePlanLib

    End Sub
    Private Sub PerformLogicBindings()
        With oNursingCarePlanLib
            AddHandler .GSel1.DataGrid.CurrentCellChanged, AddressOf ActionOn_Gsel1_DataGrid_CurrentCellChanged
            AddHandler .GSel1.gInsert.Click, AddressOf ActionOn_Gsel1_Insert_Click
            AddHandler .GSel1.gEdit.Click, AddressOf ActionOn_Gsel1_Edit_Click
            AddHandler .GSel1.gDelete.Click, AddressOf ActionOn_Gsel1_Delete_Click
            AddHandler .GSel1.gOK.Click, AddressOf ActionOn_Gsel1_Ok_Click
            AddHandler .GSel1.gCancel.Click, AddressOf ActionOn_Gsel1_Cancel_Click
            AddHandler .GSel1.DataGrid.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gInsert.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gEdit.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gDelete.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gOK.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .GSel1.gCancel.GotFocus, AddressOf ActionDisableSpellChkr

            AddHandler .btnApply.Click, AddressOf ActionOn_Apply_Click
            AddHandler .btnCancel.Click, AddressOf ActionOn_Cancel_Click
            AddHandler .btnOK.Click, AddressOf ActionOn_Ok_Click

            AddHandler .Edit1.GotFocus, AddressOf ActionOn_Edit1_GotFocus
            AddHandler .Edit2.GotFocus, AddressOf ActionOn_Edit2_GotFocus
            AddHandler .Edit3.TextChanged, AddressOf ActionOn_Edit3_TextChanged
            AddHandler .Edit4.GotFocus, AddressOf ActionOn_Edit4_GotFocus
            AddHandler .Edit5.GotFocus, AddressOf ActionOn_Edit5_GotFocus

            AddHandler .List1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .List3.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .ListBox2.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .ListBox3.GotFocus, AddressOf ActionDisableSpellChkr

        End With 'oNursingCarePlanLib
    End Sub

    Friend Sub ActionOn_Gsel1_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oNursingCarePlanLib
            InEdit = False
            .GSel1.DataGrid.ReadOnly = False
            .GSel1.DataGrid.AllowNavigation = True
            .GSel1.DataGrid.Enabled = True
            Try
                .BindingContext(dsCarePlans.Tables("CarePlans")).EndCurrentEdit()
                .BindingContext(dsCarePlans.Tables("CarePlans")).Position = .BindingContext(dsCarePlans.Tables("CarePlans")).Count - 1
                .BindingContext(dsCarePlans.Tables("CarePlans")).AddNew()
                .BindingContext(dsCarePlans.Tables("CarePlans")).Position = .BindingContext(dsCarePlans.Tables("CarePlans")).Count - 1
                Dim NewRowDex As Integer = .BindingContext(dsCarePlans.Tables("CarePlans")).Position
                '0. careplanname, 
                '1. subjectivedata, 
                '2. objectivedata, 
                '3. etiology, 
                '4. diagnosis, 
                '5. evaluation, 
                '6. careplanlib_key 
                dsCarePlans.Tables(0).Rows(NewRowDex)(0) = ""
                dsCarePlans.Tables(0).Rows(NewRowDex)(1) = ""
                dsCarePlans.Tables(0).Rows(NewRowDex)(2) = ""
                dsCarePlans.Tables(0).Rows(NewRowDex)(3) = ""
                dsCarePlans.Tables(0).Rows(NewRowDex)(4) = ""
                dsCarePlans.Tables(0).Rows(NewRowDex)(5) = ""
                dsCarePlans.Tables(0).Rows(NewRowDex)(6) = -1

                .GSel1.DataGrid.CurrentRowIndex = .BindingContext(dsCarePlans.Tables("CarePlans")).Count - 1
                .GSel1.DataGrid.Refresh()
                .Refresh()
                dsCarePlans.Tables("CarePlans").Rows(.GSel1.DataGrid.CurrentRowIndex)(2) = GetaKey("careplanlib")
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
        End With 'oNursingCarePlanLib

        CPemabler(True)

    End Sub 'ActionOn_g1Insert_Click

    Friend Sub ActionOn_Gsel1_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oNursingCarePlanLib
            dsCarePlans.Tables("CarePlans").Rows(.GSel1.DataGrid.CurrentRowIndex).BeginEdit()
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
        End With 'oNursingCarePlanLib

        CPemabler(True)

    End Sub 'ActionOn_g1Edit_Click

    Friend Sub ActionOn_Gsel1_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oNursingCarePlanLib
            .BindingContext(dsCarePlans.Tables("CarePlans")).RemoveAt(.GSel1.DataGrid.CurrentRowIndex)
            dsCarePlans.Tables("CarePlans").Rows(.GSel1.DataGrid.CurrentRowIndex).EndEdit()
            daCarePlans.Update(dsCarePlans.Tables("CarePlans"))
        End With 'oNursingCarePlanLib

    End Sub 'ActionOn_g1Delete_Click

    Friend Sub ActionOn_Gsel1_Ok_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oNursingCarePlanLib
            If "" <> dsCarePlans.Tables("CarePlans").Rows(.GSel1.DataGrid.CurrentRowIndex)(0).trim Then
                dsCarePlans.Tables("CarePlans").Rows(.GSel1.DataGrid.CurrentRowIndex).EndEdit()
                Try
                    daCarePlans.Update(dsCarePlans.Tables("CarePlans"))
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
        End With 'oNursingCarePlanLib

        UpdateLinkItems()
        CPemabler(False)

    End Sub 'ActionOn_g1Ok_Click

    Friend Sub ActionOn_Gsel1_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oNursingCarePlanLib
            .BindingContext(dsCarePlans.Tables("CarePlans")).CancelCurrentEdit()
            If InEdit Then
                dsCarePlans.Tables("CarePlans").Rows(.GSel1.DataGrid.CurrentRowIndex).CancelEdit()
                dsCarePlans.Tables("CarePlans").Rows(.GSel1.DataGrid.CurrentRowIndex).RejectChanges()
            Else
                .BindingContext(dsCarePlans.Tables("CarePlans")).RemoveAt(.GSel1.DataGrid.CurrentRowIndex)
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
        End With 'oNursingCarePlanLib

        UpdateLinkItems()
        CPemabler(False)

    End Sub 'ActionOn_g1Cancel_Click
    Private Sub UpdateLinkItems()
        Dim tq As String
        'LinkedConditions(0, 3)                 ConditionsRay(0, 2)
        Dim k, i As Integer
        Dim ItemFound As Boolean
        Dim Item_key As Integer
        Dim new_key As String

        For k = 0 To oNursingCarePlanLib.List1.CheckedItems.Count - 1
            ItemFound = False
            For i = 0 To LinkedConditions.GetUpperBound(0)
                If LinkedConditions(i).Title.Trim = oNursingCarePlanLib.List1.CheckedItems.Item(k).Trim Then
                    ItemFound = True
                    Exit For
                End If
            Next
            If Not ItemFound Then
                For i = 0 To ConditionsRay.GetUpperBound(0)
                    If ConditionsRay(i).Condition.Trim = oNursingCarePlanLib.List1.CheckedItems.Item(k).Trim Then
                        tq = "Insert into libcondlink (careplanlibkey, condition_key, libcondlink_key) values ("
                        tq = tq + dsCarePlans.Tables(0).Rows(oNursingCarePlanLib.GSel1.DataGrid.CurrentRowIndex)(6).ToString.Trim
                        '6. careplanlib_key 
                        tq = tq + "," + ConditionsRay(i).Condition_key.ToString.Trim '1. condition_key()
                        tq = tq + "," + GetaKey("libcondlink").ToString.Trim + ")"
                        Try
                            Dim oAdapt As New OdbcCommand(tq, CarePlansConnection)
                            oAdapt.Transaction = CarePlansTrans
                            oAdapt.ExecuteNonQuery()
                        Catch ex As Exception
                            MsgBox("Unable to Insert into table libcondlink item  " + ConditionsRay(i).Condition.Trim + " : " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Execution Failed")
                        End Try
                        Exit For
                    End If
                Next
            End If
        Next
        If LinkedConditions(0).Title.Trim <> "" Then
            For k = 0 To LinkedConditions.GetUpperBound(0)
                ItemFound = False
                Item_key = LinkedConditions(k).LibCondLink_key
                For i = 0 To oNursingCarePlanLib.List1.CheckedItems.Count - 1
                    If LinkedConditions(k).Title.Trim = oNursingCarePlanLib.List1.CheckedItems.Item(i).Trim Then
                        ItemFound = True
                        Exit For
                    End If
                Next
                If Not ItemFound Then
                    tq = "Delete libcondlink where libcondlink_key =" + Item_key.ToString.Trim
                    Try
                        Dim oAdapt As New OdbcCommand(tq, CarePlansConnection)
                        oAdapt.Transaction = CarePlansTrans
                        oAdapt.ExecuteNonQuery()
                    Catch ex As Exception
                        MsgBox("Unable to delete from table libcondlink item  " + LinkedConditions(k).Title + " : " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Execution Failed")
                    End Try
                End If
            Next
        End If

        '!' linked diseases
        '       0. icd9.title as title, 
        '       1. careplanlibkey, 
        '       2. libicd9link.icd9_key, 
        '       3. libicd9link_key()
        '!' Load the Disease array
        '       0. title, 
        '       1. icd9_key()
        For k = 0 To oNursingCarePlanLib.List3.CheckedItems.Count - 1
            ItemFound = False
            For i = 0 To LinkedDiseases.GetUpperBound(0)
                If LinkedDiseases(i).Title.Trim = oNursingCarePlanLib.List3.CheckedItems.Item(k).Trim Then
                    ItemFound = True
                    Exit For
                End If
            Next
            If Not ItemFound Then
                For i = 0 To DiseaseRay.GetUpperBound(0)
                    If DiseaseRay(i).Title.Trim = oNursingCarePlanLib.List3.CheckedItems.Item(k).Trim Then
                        tq = "Insert into libicd9link (careplanlibkey, icd9_key, libicd9link _key) values ("
                        tq = tq + dsCarePlans.Tables(0).Rows(oNursingCarePlanLib.GSel1.DataGrid.CurrentRowIndex)(6).ToString.Trim '6. careplanlib_key 
                        tq = tq + "," + DiseaseRay(i).ICD9_key '1. icd9_key()
                        tq = tq + "," + GetaKey("libicd9link").ToString.Trim + ")"
                        Try
                            Dim oAdapt As New OdbcCommand(tq, CarePlansConnection)
                            oAdapt.Transaction = CarePlansTrans
                            oAdapt.ExecuteNonQuery()
                        Catch ex As Exception
                            MsgBox("Unable to Insert into table libicd9link item  " + DiseaseRay(i).Title.Trim + " : " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Execution Failed")
                        End Try
                        Exit For
                    End If
                Next
            End If
        Next
        If LinkedDiseases(0).Title.Trim <> "" Then
            For k = 0 To LinkedDiseases.GetUpperBound(0)
                ItemFound = False
                Item_key = LinkedDiseases(k).LibICD9Link_key
                For i = 0 To oNursingCarePlanLib.List3.CheckedItems.Count - 1
                    If LinkedDiseases(k).Title.Trim = oNursingCarePlanLib.List3.CheckedItems.Item(i).Trim Then
                        ItemFound = True
                        Exit For
                    End If
                Next
                If Not ItemFound Then
                    tq = "Delete libcondlink where libicd9link_key =" + Item_key.ToString.Trim
                    Try
                        Dim oAdapt As New OdbcCommand(tq, CarePlansConnection)
                        oAdapt.Transaction = CarePlansTrans
                        oAdapt.ExecuteNonQuery()
                    Catch ex As Exception
                        MsgBox("Unable to delete from table libcondlink item  " + LinkedDiseases(k).Title.Trim + " : " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Execution Failed")
                    End Try
                End If
            Next
        End If
        '!'linked planning items
        '       0.ncpplanninglib.need, 
        '       1.ncpplanninglib.goals, 
        '       2.careplanlibkey, 
        '       3.libnplanlink.ncpp_key, 
        '       4.libnplanlink_key()
        '!'Planning items array
        '       0. need, 
        '       1. goals, 
        '       2. ncpp_key 
        For k = 0 To oNursingCarePlanLib.ListBox2.CheckedItems.Count - 1
            ItemFound = False
            For i = 0 To LinkedPlanningItems.GetUpperBound(0)
                If LinkedPlanningItems(i).Need + Chr(9) + LinkedPlanningItems(i).Goals = oNursingCarePlanLib.ListBox2.CheckedItems.Item(k) Then
                    ItemFound = True
                    Exit For
                End If
            Next
            If Not ItemFound Then
                For i = 0 To PlanningItemsRay.GetUpperBound(0)
                    If PlanningItemsRay(i).Need + Chr(9) + PlanningItemsRay(i).Goals = oNursingCarePlanLib.ListBox2.CheckedItems.Item(k) Then
                        tq = "Insert into libnplanlink (careplanlibkey, ncpp, libnplanlink _key) values ("
                        tq = tq + dsCarePlans.Tables(0).Rows(oNursingCarePlanLib.GSel1.DataGrid.CurrentRowIndex)(6).ToString.Trim '6. careplanlib_key 
                        tq = tq + "," + PlanningItemsRay(i).ncpp_key.ToString.Trim 'ncpp_key
                        tq = tq + "," + GetaKey("libnplanlink").ToString.Trim + ")"
                        Try
                            Dim oAdapt As New OdbcCommand(tq, CarePlansConnection)
                            oAdapt.Transaction = CarePlansTrans
                            oAdapt.ExecuteNonQuery()
                        Catch ex As Exception
                            MsgBox("Unable to Insert into table libnplanlink item  " + PlanningItemsRay(i).Need + " : " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Execution Failed")
                        End Try
                        Exit For
                    End If
                Next
            End If
        Next
        If LinkedPlanningItems(0).Need.Trim <> "" Then
            For k = 0 To LinkedPlanningItems.GetUpperBound(0)
                ItemFound = False
                Item_key = LinkedPlanningItems(k).LibNPlanLink_key
                For i = 0 To oNursingCarePlanLib.ListBox2.CheckedItems.Count - 1
                    If LinkedPlanningItems(k).Need + Chr(9) + LinkedPlanningItems(k).Goals = oNursingCarePlanLib.ListBox2.CheckedItems.Item(i) Then
                        ItemFound = True
                        Exit For
                    End If
                Next
                If Not ItemFound Then
                    tq = "Delete libcondlink where libnplanlink_key =" + Item_key.ToString.Trim
                    Try
                        Dim oAdapt As New OdbcCommand(tq, CarePlansConnection)
                        oAdapt.Transaction = CarePlansTrans
                        oAdapt.ExecuteNonQuery()
                    Catch ex As Exception
                        MsgBox("Unable to delete from table libcondlink item  " + LinkedPlanningItems(k).Need.Trim + " : " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Execution Failed")
                    End Try
                End If
            Next
        End If
        '!'linked interventions
        '       0. nurseintervlib.shortdesc, 
        '       1. nurseintervlib.intervtype, 
        '       2. nurseintervlib.linktype, 
        '       3. careplanlibkey, 
        '       4. libnintervlink.nurseinterv_key, 
        '       5. libnintervlink_key()
        '!'Interventions array
        '       0. shortdesc, 
        '       1. intervtype, 
        '       2. linktype, 
        '       3. nurseinterv_key()
        For k = 0 To oNursingCarePlanLib.ListBox3.CheckedItems.Count - 1
            ItemFound = False
            For i = 0 To LinkedInterventions.GetUpperBound(0)
                If LinkedInterventions(i).ShortDesc.Trim + Chr(9) + LinkedInterventions(i).IntervType.Trim + Chr(9) + LinkedInterventions(i).LinkType.Trim = oNursingCarePlanLib.ListBox3.CheckedItems.Item(k).trim Then
                    ItemFound = True
                    Exit For
                End If
            Next
            If Not ItemFound Then
                For i = 0 To InterventionRay.GetUpperBound(0)
                    If InterventionRay(i).ShortDesc.Trim + Chr(9) + InterventionRay(i).IntervType.Trim + Chr(9) + InterventionRay(i).LinkType.Trim = oNursingCarePlanLib.ListBox3.CheckedItems.Item(k).Trim Then
                        tq = "Insert into libnplanlink (careplanlibkey, nurseinterv_key, libnintervlink_key) values ("
                        tq = tq + dsCarePlans.Tables(0).Rows(oNursingCarePlanLib.GSel1.DataGrid.CurrentRowIndex)(6).ToString.Trim '6. careplanlib_key 
                        tq = tq + "," + InterventionRay(i).NurseInterv_key 'nurseinterv_key
                        tq = tq + "," + GetaKey("libnintervlink").ToString.Trim + ")"
                        Try
                            Dim oAdapt As New OdbcCommand(tq, CarePlansConnection)
                            oAdapt.Transaction = CarePlansTrans
                            oAdapt.ExecuteNonQuery()
                        Catch ex As Exception
                            MsgBox("Unable to Insert into table libnplanlink item  " + InterventionRay(i).ShortDesc.Trim + " : " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Execution Failed")
                        End Try
                        Exit For
                    End If
                Next
            End If
        Next
        If LinkedInterventions(0).ShortDesc.Trim <> "" Then
            For k = 0 To LinkedInterventions.GetUpperBound(0)
                ItemFound = False
                Item_key = LinkedInterventions(k).LibNIntervLink_key
                For i = 0 To oNursingCarePlanLib.ListBox3.CheckedItems.Count - 1
                    If LinkedInterventions(k).ShortDesc.Trim + Chr(9) + LinkedInterventions(k).IntervType.Trim + Chr(9) + LinkedInterventions(i).LinkType.Trim = oNursingCarePlanLib.ListBox3.CheckedItems.Item(i).Trim Then
                        ItemFound = True
                        Exit For
                    End If
                Next
                If Not ItemFound Then
                    tq = "Delete libnintervlink where libnintervlink_key =" + Item_key.ToString.Trim
                    Try
                        Dim oAdapt As New OdbcCommand(tq, CarePlansConnection)
                        oAdapt.Transaction = CarePlansTrans
                        oAdapt.ExecuteNonQuery()
                    Catch ex As Exception
                        MsgBox("Unable to delete from table libnplanlink item  " + LinkedInterventions(k).ShortDesc.Trim + " : " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Execution Failed")
                    End Try
                End If
            Next
        End If
    End Sub
    Friend Sub ActionOn_Apply_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        Try
            oNursingCarePlanLib.BindingContext(dsCarePlans.Tables("careplans")).EndCurrentEdit()
            daCarePlans.Update(dsCarePlans.Tables("careplans"))
        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        Try
            CarePlansTrans.Commit()
            CarePlansTransCommitted = True
        Catch ex As Exception
            MsgBox("Unable to save careplans changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        dsCarePlans.Tables("careplans").Rows(oNursingCarePlanLib.GSel1.DataGrid.CurrentRowIndex).AcceptChanges()

        dropconn(CarePlansConnection)
        dsCarePlans.Clear()
        GetCarePlanData()

    End Sub 'ActionOnApplyClick

    Friend Sub ActionOn_Ok_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        If FromCarePlan Then
            With NursingCarePlanForm
                '!' CarePlanLib form
                '0. careplanname, 
                '1. subjectivedata, 
                '2. objectivedata, 
                '3. etiology, 
                '4. diagnosis, 
                '5. evaluation, 
                '6. careplanlib_key 

                '!' CarePlan form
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
                '.dscareplans.tables(0).rows(.Gsel1.DataGrid.currentrowindex)(0) = Me.dsCarePlans.Tables(0).Rows(Me.Gsel1.DataGrid.CurrentRowIndex)(0)
                '.dscareplans.tables(0).rows(.Gsel1.DataGrid.currentrowindex)(5) = Me.dsCarePlans.Tables(0).Rows(Me.Gsel1.DataGrid.CurrentRowIndex)(1)
                '.dscareplans.tables(0).rows(.Gsel1.DataGrid.currentrowindex)(6) = Me.dsCarePlans.Tables(0).Rows(Me.Gsel1.DataGrid.CurrentRowIndex)(2)
                '.dscareplans.tables(0).rows(.Gsel1.DataGrid.currentrowindex)(7) = Me.dsCarePlans.Tables(0).Rows(Me.Gsel1.DataGrid.CurrentRowIndex)(3)
                '.dscareplans.tables(0).rows(.Gsel1.DataGrid.currentrowindex)(8) = Me.dsCarePlans.Tables(0).Rows(Me.Gsel1.DataGrid.CurrentRowIndex)(4)
                '.dscareplans.tables(0).rows(.Gsel1.DataGrid.currentrowindex)(9) = Me.dsCarePlans.Tables(0).Rows(Me.Gsel1.DataGrid.CurrentRowIndex)(7)
                '.dscareplans.tables(0).rows(.Gsel1.DataGrid.currentrowindex)(14) = Me.dsCarePlans.Tables(0).Rows(Me.Gsel1.DataGrid.CurrentRowIndex)(6)
                Dim Tcareplanname As String
                Dim Tdiagnosis As String
                Dim Tsubjectivedata As String
                Dim Tobjectivedata As String
                Dim Tetiology As String
                Dim Tevaluation As String
                Dim Tcareplanlib_key As Integer

                Tcareplanname = .dsCarePlans.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(0)
                Tdiagnosis = .dsCarePlans.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(1)
                Tsubjectivedata = .dsCarePlans.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(2)
                Tobjectivedata = .dsCarePlans.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(3)
                Tetiology = .dsCarePlans.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(4)
                Tevaluation = .dsCarePlans.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(5)
                Tcareplanlib_key = .dsCarePlans.Tables(0).Rows(.Gsel1.DataGrid.CurrentRowIndex)(6)

                NewCP(0).careplanname = Tcareplanname.Trim
                NewCP(0).diagnosis = Tdiagnosis
                NewCP(0).subjectivedata = Tsubjectivedata
                NewCP(0).objectivedata = Tobjectivedata
                NewCP(0).etiology = Tetiology
                NewCP(0).evaluation = Tevaluation
                NewCP(0).careplanlib_key = Tcareplanlib_key

                'careplanform.refreshme()
                'careplanlibform.alwaysontop=.f.
            End With
        Else

            Try
                oNursingCarePlanLib.BindingContext(dsCarePlans.Tables("careplans")).EndCurrentEdit()
                daCarePlans.Update(dsCarePlans.Tables("careplans"))
            Catch ex As Exception
                MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
            Try
                CarePlansTrans.Commit()
                CarePlansTransCommitted = True
            Catch ex As Exception
                MsgBox("Unable to save careplans changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
            dsCarePlans.Tables("careplans").Rows(oNursingCarePlanLib.GSel1.DataGrid.CurrentRowIndex).AcceptChanges()
        End If

    End Sub 'ActionOnOkClick

    Friend Sub ActionOn_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)
        If FromCarePlan Then
            NursingCarePlanForm.NewCP(0).careplanname = "SELECT CANCELED"
        Else
            CarePlansTrans.Rollback()
        End If
        Canceling = True
        dsCarePlans.Clear()
        dsCarePlans.Dispose()
        dsCarePlans = Nothing
        daCarePlans.Dispose()
        daCarePlans = Nothing

    End Sub 'ActionOnCancelClick

    Friend Sub ActionOn_Gsel1_DataGrid_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs)

        oNursingCarePlanLib.BindingContext(dsCarePlans.Tables("CarePlans")).EndCurrentEdit()
        daCarePlans.Update(dsCarePlans.Tables("CarePlans"))
        LoadComponents()

    End Sub 'ActionOnDataGrid1_CurrentCellChanged

    Friend Sub ActionDisableSpellChkr(ByVal sender As Object, ByVal e As System.EventArgs)

        NursingCarePlanForm.btnSpellChkr.Enabled = False

    End Sub 'ActionDisableSpellChkr

    Friend Sub ActionOn_Edit1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oNursingCarePlanLib
            .btnSpellChkr.Enabled = True
            TextToCheck = .Edit1.Text
            ControlBeingChecked = .Edit1
        End With 'oNursingCarePlanLib

    End Sub 'ActionOnEdit1_GotFocus

    Friend Sub ActionOn_Edit3_TextChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oNursingCarePlanLib
            .btnSpellChkr.Enabled = True
            TextToCheck = .Edit3.Text
            ControlBeingChecked = .Edit3
        End With 'oNursingCarePlanLib

    End Sub 'ActionOnEdit3_TextChanged

    Friend Sub ActionOn_Edit5_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oNursingCarePlanLib
            .btnSpellChkr.Enabled = True
            TextToCheck = .Edit5.Text
            ControlBeingChecked = .Edit5
        End With 'oNursingCarePlanLib

    End Sub 'ActionOnEdit5_GotFocus

    Friend Sub ActionOn_Edit2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oNursingCarePlanLib
            .btnSpellChkr.Enabled = True
            TextToCheck = .Edit2.Text
            ControlBeingChecked = .Edit2
        End With 'oNursingCarePlanLib

    End Sub 'ActionOnEdit2_GotFocus

    Friend Sub ActionOn_Edit4_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oNursingCarePlanLib
            .btnSpellChkr.Enabled = True
            TextToCheck = .Edit4.Text
            ControlBeingChecked = .Edit4
        End With 'oNursingCarePlanLib

    End Sub 'ActionOnEdit4_GotFocus

End Class
