Imports System.Data.Odbc
Imports System.IO
Imports PPSGlobal
Imports System.Reflection
Public Class NurseingCarePlanLib
    'Inherits gForm.gForm
    Public origHeight As Integer
    Public origWidth As Integer
    Friend WithEvents g1Cancel As System.Windows.Forms.Button
    Friend WithEvents g1Ok As System.Windows.Forms.Button
    Friend WithEvents g1Delete As System.Windows.Forms.Button
    Friend WithEvents g1Edit As System.Windows.Forms.Button
    Friend WithEvents g1Insert As System.Windows.Forms.Button
    Friend WithEvents DataGrid1 As System.Windows.Forms.DataGrid
    Friend WithEvents TabControl1 As System.Windows.Forms.TabControl
    Friend WithEvents TabPage1 As System.Windows.Forms.TabPage
    Friend WithEvents TabPage2 As System.Windows.Forms.TabPage
    Friend WithEvents TabPage3 As System.Windows.Forms.TabPage
    Friend WithEvents TabPage4 As System.Windows.Forms.TabPage
    Friend WithEvents Edit4 As HTextBox
    Friend WithEvents Edit3 As HTextBox
    Friend WithEvents Edit2 As HTextBox
    Friend WithEvents Edit1 As HTextBox
    Friend WithEvents Label5 As System.Windows.Forms.Label
    Friend WithEvents Label4 As System.Windows.Forms.Label
    Friend WithEvents Label3 As System.Windows.Forms.Label
    Friend WithEvents Label2 As System.Windows.Forms.Label
    Friend WithEvents Label1 As System.Windows.Forms.Label
    Friend WithEvents Edit5 As HTextBox
    Friend WithEvents GroupBox2 As System.Windows.Forms.GroupBox
    Friend WithEvents List3 As System.Windows.Forms.CheckedListBox
    Friend WithEvents Label9 As System.Windows.Forms.Label
    Friend WithEvents Label7 As System.Windows.Forms.Label
    Friend WithEvents GroupBox1 As System.Windows.Forms.GroupBox
    Friend WithEvents Label8 As System.Windows.Forms.Label
    Friend WithEvents List1 As System.Windows.Forms.CheckedListBox
    Friend WithEvents Label6 As System.Windows.Forms.Label
    Friend WithEvents Label10 As System.Windows.Forms.Label
    Friend WithEvents ListBox2 As System.Windows.Forms.CheckedListBox
    Friend WithEvents Label13 As System.Windows.Forms.Label
    Friend WithEvents ListBox3 As System.Windows.Forms.CheckedListBox
    Public MouseIsDown = 0
    Private StuffCmd As OdbcCommand
    Private StuffConnection As New OdbcConnection(strconn)
    Public daStuff As New OdbcDataAdapter
    Public dsStuff As New DataSet
    Dim StuffTrans As OdbcTransaction

    Private CarePlansCmd As OdbcCommand
    Private CarePlansConnection As New OdbcConnection(strconn)
    Public daCarePlans As New OdbcDataAdapter
    Public dsCarePlans As New DataSet
    Dim CarePlansTrans As OdbcTransaction

    Public StuffConnectionOpen As Boolean
    Public InterventionsTransCommitted, ComponentsTransCommitted, CarePlansTransCommitted, ICD9TransCommitted, PlanItemsTransCommitted As Boolean
    Public CanInsertInterventions, CanEditInterventions, CanDeleteInterventions As Boolean
    Public CanInsertCarePlans, CanEditCarePlans, CanDeleteCarePlans As Boolean
    Public CanInsertICD9, CanEditICD9, CanDeleteICD9 As Boolean
    Public CanInsertComponents, CanEditComponents, CanDeleteComponents As Boolean
    Public CanInsertPlanItems, CanEditPlanItems, CanDeletePlanItems As Boolean
    Public InLoad As Boolean = True
    Public InEdit As Boolean = False
    Public Canceling As Boolean = False
    Public LinkedConditions(0, 3) As String
    Public LinkedDiseases(0, 3) As String
    Public LinkedInterventions(0, 5) As String
    Public ConditionsRay(0, 2) As String
    Public DiseaseRay(0, 2) As String
    Public InterventionRay(0, 3) As String
    Public PlanningItemsRay(0, 2) As String
    Public LinkedPlanningItems(0, 4) As String
    Public AllStaffTable As New DataTable
    Public InInit As Boolean

    Private Sub NurseingCarePlanLib_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
        NurseingCarePlanLibForm = Me
        Me.Visible = False
        origHeight = Me.Height
        origWidth = Me.Width
        Me.origHeight = Me.ClientSize.Height
        Me.origWidth = Me.ClientSize.Width
        Height = PPSMainForm.ClientRectangle.Height - SystemInformation.MenuHeight
        Width = PPSMainForm.ClientRectangle.Width
        Top = heightTitleBar + SystemInformation.MenuHeight + borderSize
        Left = 0
        ResizeMe2(Me)
        Me.Text = ReferToCP + " Library"
        If fromcareplan Then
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

        GetCarePlanData()
        '0. careplanname, 
        '1. subjectivedata, 
        '2. objectivedata, 
        '3. etiology, 
        '4. diagnosis, 
        '5. evaluation, 
        '6. careplanlib_key 
        Me.DataGrid1.DataSource = dsCarePlans
        Me.DataGrid1.DataMember = "CarePlans"
        Dim ts1 As New DataGridTableStyle
        ts1.MappingName = "CarePlans"
        Dim myDataCol As New DataGridTextBoxColumn
        With ts1.GridColumnStyles
            ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
            With .Item(0)
                .HeaderText = "Care Plan"
                .MappingName = "careplanname"
                .Width = 0.97 * Me.DataGrid1.Width
                .NullText = String.Empty
            End With
            ts1.GridColumnStyles.Add(myDataCol)
            DataGrid1.TableStyles.Add(ts1)
        End With
        Me.DataGrid1.CaptionVisible = False
        Me.g1Insert.Width = Me.DataGrid1.Width * 0.33
        Me.g1Edit.Left = Me.g1Insert.Left + Me.g1Insert.Width '+ 1
        Me.g1Edit.Width = Me.DataGrid1.Width * 0.33
        Me.g1Delete.Width = Me.DataGrid1.Width * 0.33
        Me.g1Delete.Left = Me.g1Edit.Left + Me.g1Edit.Width '+ 1
        Me.g1Insert.Enabled = CanInsertCarePlans
        Me.g1Edit.Enabled = CanEditCarePlans
        Me.g1Delete.Enabled = CanDeleteCarePlans
        Me.g1Ok.Width = Me.DataGrid1.Width * 0.5
        Me.g1Cancel.Width = Me.g1Ok.Width
        Me.g1Ok.Left = Me.DataGrid1.Left
        Me.g1Cancel.Left = Me.g1Ok.Left + Me.g1Ok.Width
        Me.g1Insert.Visible = True
        Me.g1Edit.Visible = True
        Me.g1Delete.Visible = True
        Me.g1Ok.Visible = False
        Me.g1Cancel.Visible = False
        Me.DataGrid1.ReadOnly = True
        Me.DataGrid1.AllowNavigation = True

        '0. careplanname, 
        Me.Edit1.DataBindings.Add("Text", dsCarePlans, "CarePlans.subjectivedata") '1. subjectivedata, 
        Me.Edit2.DataBindings.Add("Text", dsCarePlans, "CarePlans.objectivedata") '2. objectivedata, 
        Me.Edit3.DataBindings.Add("Text", dsCarePlans, "CarePlans.etiology") '3. etiology, 
        Me.Edit4.DataBindings.Add("Text", dsCarePlans, "CarePlans.diagnosis") '4. diagnosis, 
        Me.Edit5.DataBindings.Add("Text", dsCarePlans, "CarePlans.evaluation") '5. evaluation, 
        '6. careplanlib_key 
        If fromcareplan Then
            Me.g1Insert.Visible = False
            Me.g1Edit.Visible = False
            Me.g1Delete.Visible = False
            Me.btnSpellChkr.Visible = False
            Me.btnApply.Visible = False
            Me.btnOK.Text = "Select"
        End If
        CPemabler(False)
        LoadComponents()


    End Sub
    Private Sub GetCarePlanData()
        If CarePlansTransCommitted Then
            GetCarePlansConnection()
            CarePlansTrans = CarePlansConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
            CarePlansCmd.Transaction = CarePlansTrans
            CarePlansTransCommitted = False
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
        tq = tq + dsCarePlans.Tables(0).Rows(IIf(Me.DataGrid1.CurrentRowIndex >= 0, Me.DataGrid1.CurrentRowIndex, 0))(6).ToString.Trim
        '0. conditionslib.condition as title, 
        '1. careplanlibkey, 
        '2. libcondlink.condition_key, 
        '3. libcondlink_key()
        Try
            StuffCmd.CommandText = tq
            daStuff.SelectCommand = StuffCmd
            daStuff.Fill(dsStuff, "lconditions")
            If dsStuff.Tables("lconditions").Rows.Count > 0 Then
                ReDim LinkedConditions(dsStuff.Tables("lconditions").Rows.Count - 1, 3)
                Dim z As Integer = 0
                Dim TableRow As DataRow
                For Each TableRow In dsStuff.Tables("lconditions").Rows
                    LinkedConditions(z, 0) = TableRow("title").trim
                    LinkedConditions(z, 1) = TableRow("careplanlibkey").ToString.Trim
                    LinkedConditions(z, 2) = TableRow("condition_key").ToString.Trim
                    LinkedConditions(z, 3) = TableRow("libcondlink_key").ToString.Trim
                    z = z + 1
                Next
            Else
                ReDim LinkedConditions(0, 3)
                LinkedConditions(0, 0) = ""
                LinkedConditions(0, 1) = "-9"
                LinkedConditions(0, 2) = "-9"
                LinkedConditions(0, 3) = "-9"
            End If
        Catch ex As Exception
            MsgBox("Error: Unable to access libcondlink table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select libcondlink")
            ReDim LinkedConditions(0, 3)
            LinkedConditions(0, 0) = ""
            LinkedConditions(0, 1) = "-9"
            LinkedConditions(0, 2) = "-9"
            LinkedConditions(0, 3) = "-9"
        End Try
        '!'
        '!' Load linked diseases
        '!'
        tq = "Select icd9.title as title, careplanlibkey, libicd9link.icd9_key, libicd9link_key from libicd9link join icd9 on icd9.icd9_key = libicd9link.icd9_key where careplanlibkey="
        tq = tq + dsCarePlans.Tables(0).Rows(IIf(Me.DataGrid1.CurrentRowIndex >= 0, Me.DataGrid1.CurrentRowIndex, 0))(6).ToString.Trim
        '0. icd9.title as title, 
        '1. careplanlibkey, 
        '2. libicd9link.icd9_key, 
        '3. libicd9link_key()

        Try
            StuffCmd.CommandText = tq
            daStuff.SelectCommand = StuffCmd
            daStuff.Fill(dsStuff, "lDiseases")
            If dsStuff.Tables("lDiseases").Rows.Count > 0 Then
                ReDim LinkedDiseases(dsStuff.Tables("lDiseases").Rows.Count - 1, 3)
                Dim z As Integer = 0
                Dim TableRow As DataRow
                For Each TableRow In dsStuff.Tables("lDiseases").Rows
                    LinkedDiseases(z, 0) = TableRow("title").trim
                    LinkedDiseases(z, 1) = TableRow("careplanlibkey").ToString.Trim
                    LinkedDiseases(z, 2) = TableRow("icd9_key").ToString.Trim
                    LinkedDiseases(z, 3) = TableRow("libicd9link_key").ToString.Trim
                    z = z + 1
                Next
            Else
                ReDim LinkedDiseases(0, 3)
                LinkedDiseases(0, 0) = ""
                LinkedDiseases(0, 1) = "-9"
                LinkedDiseases(0, 2) = "-9"
                LinkedDiseases(0, 3) = "-9"
            End If
        Catch ex As Exception
            MsgBox("Error: Unable to access libicd9link table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select libicd9link")
            ReDim LinkedDiseases(0, 3)
            LinkedDiseases(0, 0) = ""
            LinkedDiseases(0, 1) = "-9"
            LinkedDiseases(0, 2) = "-9"
            LinkedDiseases(0, 3) = "-9"
        End Try
        '!'
        '!' Load linked interventions
        '!'
        tq = "Select nurseintervlib.shortdesc, nurseintervlib.intervtype, nurseintervlib.linktype, careplanlibkey, libnintervlink.nurseinterv_key, libnintervlink_key from libnintervlink join nurseintervlib on nurseintervlib.nurseinterv_key "
        tq = tq + " = libnintervlink.nurseinterv_key where careplanlibkey=" + dsCarePlans.Tables(0).Rows(IIf(Me.DataGrid1.CurrentRowIndex >= 0, Me.DataGrid1.CurrentRowIndex, 0))(6).ToString.Trim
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
                ReDim LinkedInterventions(dsStuff.Tables("lInterventions").Rows.Count - 1, 5)
                Dim z As Integer = 0
                Dim TableRow As DataRow
                For Each TableRow In dsStuff.Tables("lInterventions").Rows
                    LinkedInterventions(z, 0) = TableRow("shortdesc")
                    LinkedInterventions(z, 1) = TableRow("intervtype")
                    LinkedInterventions(z, 2) = TableRow("linktype")
                    LinkedInterventions(z, 3) = TableRow("careplanlibkey").ToString.Trim
                    LinkedInterventions(z, 4) = TableRow("nurseinterv_key").ToString.Trim
                    LinkedInterventions(z, 5) = TableRow("libnintervlink_key").ToString.Trim
                    z = z + 1
                Next
            Else
                ReDim LinkedInterventions(0, 5)
                LinkedInterventions(0, 0) = ""
                LinkedInterventions(0, 1) = ""
                LinkedInterventions(0, 2) = ""
                LinkedInterventions(0, 3) = "-9"
                LinkedInterventions(0, 4) = "-9"
                LinkedInterventions(0, 5) = "-9"
            End If
        Catch ex As Exception
            MsgBox("Error: Unable to access libnintervlink table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select libnintervlink")
            ReDim LinkedInterventions(0, 5)
            LinkedInterventions(0, 0) = ""
            LinkedInterventions(0, 1) = ""
            LinkedInterventions(0, 2) = ""
            LinkedInterventions(0, 3) = "-9"
            LinkedInterventions(0, 4) = "-9"
            LinkedInterventions(0, 5) = "-9"
        End Try
        '!'
        '!' Load linked planning items
        '!'
        tq = "Select ncpplanninglib.need, ncpplanninglib.goals, careplanlibkey, libnplanlink.ncpp_key, libnplanlink_key from libnplanlink join ncpplanninglib on ncpplanninglib.ncpp_key = libnplanlink.ncpp_key "
        tq = tq + "where careplanlibkey=" + dsCarePlans.Tables(0).Rows(IIf(Me.DataGrid1.CurrentRowIndex >= 0, Me.DataGrid1.CurrentRowIndex, 0))(6).ToString.Trim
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
                ReDim LinkedPlanningItems(dsStuff.Tables("lplanningitems").Rows.Count - 1, 5)
                Dim z As Integer = 0
                Dim TableRow As DataRow
                For Each TableRow In dsStuff.Tables("lplanningitems").Rows
                    LinkedPlanningItems(z, 0) = TableRow("need")
                    LinkedPlanningItems(z, 1) = TableRow("goals")
                    LinkedPlanningItems(z, 2) = TableRow("careplanlibkey").ToString.Trim
                    LinkedPlanningItems(z, 3) = TableRow("ncpp_key").ToString.Trim
                    LinkedPlanningItems(z, 4) = TableRow("libnplanlink_key").ToString.Trim
                    z = z + 1
                Next
            Else
                ReDim LinkedPlanningItems(0, 4)
                LinkedPlanningItems(0, 0) = ""
                LinkedPlanningItems(0, 1) = ""
                LinkedPlanningItems(0, 2) = "-9"
                LinkedPlanningItems(0, 3) = "-9"
                LinkedPlanningItems(0, 4) = "-9"
            End If
        Catch ex As Exception
            MsgBox("Error: Unable to access libnintervlink table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select libnintervlink")
            ReDim LinkedPlanningItems(0, 4)
            LinkedPlanningItems(0, 0) = ""
            LinkedPlanningItems(0, 1) = ""
            LinkedPlanningItems(0, 2) = "-9"
            LinkedPlanningItems(0, 3) = "-9"
            LinkedPlanningItems(0, 4) = "-9"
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
                ReDim ConditionsRay(dsStuff.Tables("conditions").Rows.Count - 1, 2)
                Dim z As Integer = 0
                Dim TableRow As DataRow
                For Each TableRow In dsStuff.Tables("conditions").Rows
                    ConditionsRay(z, 0) = TableRow("condition").trim
                    ConditionsRay(z, 1) = TableRow("condition_key").ToString.Trim
                    ConditionsRay(z, 2) = "False"
                    z = z + 1
                Next
            Else
                ReDim ConditionsRay(0, 2)
                ConditionsRay(0, 0) = ""
                ConditionsRay(0, 1) = "-1"
                ConditionsRay(0, 2) = "False"
            End If
        Catch ex As Exception
            MsgBox("Error: Unable to access conditionslib table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select conditionslib")
            ReDim ConditionsRay(0, 2)
            ConditionsRay(0, 0) = ""
            ConditionsRay(0, 1) = "-1"
            ConditionsRay(0, 2) = "False"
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
                ReDim DiseaseRay(dsStuff.Tables("disease").Rows.Count - 1, 2)
                Dim z As Integer = 0
                Dim TableRow As DataRow
                For Each TableRow In dsStuff.Tables("disease").Rows
                    DiseaseRay(z, 0) = TableRow("title").trim
                    DiseaseRay(z, 1) = TableRow("icd9_key").ToString.Trim
                    DiseaseRay(z, 2) = "False"
                    z = z + 1
                Next
            Else
                ReDim DiseaseRay(0, 2)
                DiseaseRay(0, 0) = ""
                DiseaseRay(0, 1) = "-1"
                DiseaseRay(0, 2) = "False"
            End If
        Catch ex As Exception
            MsgBox("Error: Unable to access icd9 table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select icd9")
            ReDim DiseaseRay(0, 2)
            DiseaseRay(0, 0) = ""
            DiseaseRay(0, 1) = "-1"
            DiseaseRay(0, 2) = "False"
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
                ReDim InterventionRay(dsStuff.Tables("interventions").Rows.Count - 1, 3)
                Dim z As Integer = 0
                Dim TableRow As DataRow
                For Each TableRow In dsStuff.Tables("interventions").Rows
                    InterventionRay(z, 0) = TableRow("shortdesc")
                    InterventionRay(z, 1) = TableRow("intervtype")
                    InterventionRay(z, 2) = TableRow("linktype")
                    InterventionRay(z, 3) = TableRow("nurseinterv_key").ToString.Trim
                    z = z + 1
                Next
            Else
                ReDim InterventionRay(0, 3)
                InterventionRay(0, 0) = ""
                InterventionRay(0, 1) = ""
                InterventionRay(0, 2) = ""
                InterventionRay(0, 3) = "-9"
            End If
        Catch ex As Exception
            MsgBox("Error: Unable to access nurseintervlib table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select nurseintervlib")
            ReDim InterventionRay(0, 3)
            InterventionRay(0, 0) = ""
            InterventionRay(0, 1) = ""
            InterventionRay(0, 2) = ""
            InterventionRay(0, 3) = "-9"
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
                ReDim PlanningItemsRay(dsStuff.Tables("planningitemss").Rows.Count - 1, 2)
                Dim z As Integer = 0
                Dim TableRow As DataRow
                For Each TableRow In dsStuff.Tables("planningitemss").Rows
                    PlanningItemsRay(z, 0) = TableRow("need")
                    PlanningItemsRay(z, 1) = TableRow("goals")
                    PlanningItemsRay(z, 2) = TableRow("ncpp_key").ToString.Trim
                    z = z + 1
                Next
            Else
                ReDim PlanningItemsRay(0, 3)
                PlanningItemsRay(0, 0) = ""
                PlanningItemsRay(0, 1) = ""
                PlanningItemsRay(0, 2) = "-9"
            End If
        Catch ex As Exception
            MsgBox("Error: Unable to access ncpplanninglib table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select ncpplanninglib")
            ReDim PlanningItemsRay(0, 3)
            PlanningItemsRay(0, 0) = ""
            PlanningItemsRay(0, 1) = ""
            PlanningItemsRay(0, 2) = "-9"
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

        'LinkedConditions(0, 3)                 ConditionsRay(0, 2)
        Dim k, i As Integer
        Dim ItemFound As Boolean
        Dim Item As String
        Me.List1.Items.Clear()
        For k = 0 To ConditionsRay.GetUpperBound(0)
            ItemFound = False
            Item = ConditionsRay(k, 0)
            For i = 0 To LinkedConditions.GetUpperBound(0)
                If LinkedConditions(i, 0) = ConditionsRay(k, 0) Then
                    ItemFound = True
                    Exit For
                End If
            Next
            If Not ItemFound Then
                'Me.List1.Items.Add(ConditionsRay(k, 0))
                Me.List1.Items.Add(Item, False)
            Else
                Me.List1.Items.Add(Item, True)
            End If
        Next

        'LinkedDiseases(0, 3)                   DiseaseRay(0, 2) 
        Me.List3.Items.Clear()
        For k = 0 To DiseaseRay.GetUpperBound(0)
            ItemFound = False
            Item = DiseaseRay(k, 0)
            For i = 0 To LinkedDiseases.GetUpperBound(0)
                If LinkedDiseases(i, 0) = DiseaseRay(k, 0) Then
                    ItemFound = True
                    Exit For
                End If
            Next
            If ItemFound Then
                Me.List3.Items.Add(Item, True)
            Else
                Me.List3.Items.Add(Item, False)
            End If
        Next

        'LinkedInterventions(0, 5)              InterventionRay(0, 3)
        Me.ListBox3.Items.Clear()
        For k = 0 To interventionray.GetUpperBound(0)
            ItemFound = False
            Item = InterventionRay(k, 0) + Chr(9) + InterventionRay(k, 1) + Chr(9) + InterventionRay(k, 2)
            For i = 0 To LinkedInterventions.GetUpperBound(0)
                If LinkedInterventions(i, 0) = InterventionRay(k, 0) Then
                    ItemFound = True
                    Exit For
                End If
            Next
            If ItemFound Then
                Me.ListBox3.Items.Add(Item, True)
            Else
                Me.ListBox3.Items.Add(Item, False)
            End If
        Next

        'LinkedPlanningItems(0, 4)              PlanningItemsRay(0, 2)
        Me.ListBox2.Items.Clear()
        For k = 0 To PlanningItemsRay.GetUpperBound(0)
            ItemFound = False
            Item = PlanningItemsRay(k, 0) + Chr(9) + PlanningItemsRay(k, 1)
            For i = 0 To LinkedPlanningItems.GetUpperBound(0)
                If LinkedPlanningItems(i, 0) = PlanningItemsRay(k, 0) Then
                    ItemFound = True
                    Exit For
                End If
            Next
            If ItemFound Then
                Me.ListBox2.Items.Add(Item, True)
            Else
                Me.ListBox2.Items.Add(Item, False)
            End If
        Next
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
        With Me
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

        End With
    End Sub

    Private Sub g1Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Insert.Click
        With Me
            InEdit = False
            .DataGrid1.ReadOnly = False
            .DataGrid1.AllowNavigation = True
            .DataGrid1.Enabled = True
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

                .DataGrid1.CurrentRowIndex = .BindingContext(dsCarePlans.Tables("CarePlans")).Count - 1
                .DataGrid1.Refresh()
                .Refresh()
                dsCarePlans.Tables("CarePlans").Rows(.DataGrid1.CurrentRowIndex)(2) = GetaKey("careplanlib")
            Catch ex As Exception
                MsgBox("Error encountered trying to add a new row to the CarePlans dataset - " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            .DataGrid1.ReadOnly = False
            .DataGrid1.AllowNavigation = False
            .DataGrid1.Enabled = True
            .g1Delete.Enabled = False
            .g1Delete.Visible = False
            .g1Edit.Visible = False
            .g1Insert.Visible = False
            .g1Ok.Visible = True
            .g1Cancel.Visible = True
        End With
        CPemabler(True)
    End Sub

    Private Sub g1Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Edit.Click
        dsCarePlans.Tables("CarePlans").Rows(DataGrid1.CurrentRowIndex).BeginEdit()
        Me.DataGrid1.ReadOnly = False
        Me.DataGrid1.AllowNavigation = False
        Me.DataGrid1.Enabled = True
        InEdit = True
        Me.g1Delete.Enabled = False
        Me.g1Delete.Visible = False
        Me.g1Edit.Visible = False
        Me.g1Insert.Visible = False
        Me.g1Ok.Visible = True
        Me.g1Cancel.Visible = True
        CPemabler(True)
    End Sub

    Private Sub g1Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Delete.Click
        Me.BindingContext(dsCarePlans.Tables("CarePlans")).RemoveAt(DataGrid1.CurrentRowIndex)
        dsCarePlans.Tables("CarePlans").Rows(DataGrid1.CurrentRowIndex).EndEdit()
        daCarePlans.Update(dsCarePlans.Tables("CarePlans"))
    End Sub

    Private Sub g1Ok_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Ok.Click
        With Me
            If "" <> dsCarePlans.Tables("CarePlans").Rows(.DataGrid1.CurrentRowIndex)(0).trim Then
                dsCarePlans.Tables("CarePlans").Rows(.DataGrid1.CurrentRowIndex).EndEdit()
                Try
                    daCarePlans.Update(dsCarePlans.Tables("CarePlans"))
                Catch ex As Exception
                    MsgBox("Unable to save changes - " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                End Try
                InEdit = False
                .g1Delete.Enabled = CanDeleteCarePlans
                .g1Insert.Enabled = CanInsertCarePlans
                .g1Edit.Enabled = CanEditCarePlans
                .g1Delete.Visible = True
                .g1Edit.Visible = True
                .g1Insert.Visible = True
                .g1Ok.Visible = False
                .g1Cancel.Visible = False
            Else
                Dim usersaid As MsgBoxResult
                usersaid = MsgBox("You must enter a Condition.  Click OK to try again.  Click Cancel to abandon.", MsgBoxStyle.Exclamation + MsgBoxStyle.OkCancel)
                If usersaid = vbCancel Then
                    g1Cancel_Click(sender, e)
                End If
            End If
        End With
        UpdateLinkItems()
        CPemabler(False)
    End Sub

    Private Sub g1Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Cancel.Click
        Me.BindingContext(dsCarePlans.Tables("CarePlans")).CancelCurrentEdit()
        If InEdit Then
            dsCarePlans.Tables("CarePlans").Rows(DataGrid1.CurrentRowIndex).CancelEdit()
            dsCarePlans.Tables("CarePlans").Rows(DataGrid1.CurrentRowIndex).RejectChanges()
        Else
            Me.BindingContext(dsCarePlans.Tables("CarePlans")).RemoveAt(DataGrid1.CurrentRowIndex)
        End If
        Dim cm As CurrencyManager = DirectCast(Me.BindingContext(DataGrid1.DataSource, DataGrid1.DataMember), CurrencyManager)
        cm.Refresh()
        Me.DataGrid1.Refresh()
        InEdit = False
        Me.g1Delete.Enabled = CanDeleteCarePlans
        Me.g1Insert.Enabled = CanInsertCarePlans
        Me.g1Edit.Enabled = CanEditCarePlans
        Me.g1Delete.Visible = True
        Me.g1Edit.Visible = True
        Me.g1Insert.Visible = True
        Me.g1Ok.Visible = False
        Me.g1Cancel.Visible = False
        UpdateLinkItems()
        CPemabler(False)
    End Sub
    Private Sub UpdateLinkItems()
        Dim tq As String
        'LinkedConditions(0, 3)                 ConditionsRay(0, 2)
        Dim k, i As Integer
        Dim ItemFound As Boolean
        Dim Item_key As String
        Dim new_key As String

        For k = 0 To Me.List1.CheckedItems.Count - 1
            ItemFound = False
            For i = 0 To LinkedConditions.GetUpperBound(0)
                If LinkedConditions(i, 0) = Me.List1.CheckedItems.Item(k) Then
                    ItemFound = True
                    Exit For
                End If
            Next
            If Not ItemFound Then
                For i = 0 To ConditionsRay.GetUpperBound(0)
                    If ConditionsRay(i, 0) = Me.List1.CheckedItems.Item(k) Then
                        tq = "Insert into libcondlink (careplanlibkey, condition_key, libcondlink_key) values ("
                        tq = tq + dsCarePlans.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(6).ToString.Trim
                        '6. careplanlib_key 
                        tq = tq + "," + ConditionsRay(i, 1) '1. condition_key()
                        tq = tq + "," + GetaKey("libcondlink").ToString.Trim + ")"
                        Try
                            Dim oAdapt As New OdbcCommand(tq, CarePlansConnection)
                            oAdapt.Transaction = CarePlansTrans
                            oAdapt.ExecuteNonQuery()
                        Catch ex As Exception
                            MsgBox("Unable to Insert into table libcondlink item  " + ConditionsRay(i, 0) + " : " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Execution Failed")
                        End Try
                        Exit For
                    End If
                Next
            End If
        Next
        If LinkedConditions(0, 0) <> "" Then
            For k = 0 To LinkedConditions.GetUpperBound(0)
                ItemFound = False
                Item_key = LinkedConditions(k, 3)
                For i = 0 To Me.List1.CheckedItems.Count - 1
                    If LinkedConditions(k, 0) = Me.List1.CheckedItems.Item(i) Then
                        ItemFound = True
                        Exit For
                    End If
                Next
                If Not ItemFound Then
                    tq = "Delete libcondlink where libcondlink_key =" + Item_key
                    Try
                        Dim oAdapt As New OdbcCommand(tq, CarePlansConnection)
                        oAdapt.Transaction = CarePlansTrans
                        oAdapt.ExecuteNonQuery()
                    Catch ex As Exception
                        MsgBox("Unable to delete from table libcondlink item  " + LinkedConditions(k, 0) + " : " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Execution Failed")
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
        For k = 0 To Me.List3.CheckedItems.Count - 1
            ItemFound = False
            For i = 0 To LinkedDiseases.GetUpperBound(0)
                If LinkedDiseases(i, 0) = Me.List3.CheckedItems.Item(k) Then
                    ItemFound = True
                    Exit For
                End If
            Next
            If Not ItemFound Then
                For i = 0 To DiseaseRay.GetUpperBound(0)
                    If DiseaseRay(i, 0) = Me.List3.CheckedItems.Item(k) Then
                        tq = "Insert into libicd9link (careplanlibkey, icd9_key, libicd9link _key) values ("
                        tq = tq + dsCarePlans.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(6).ToString.Trim '6. careplanlib_key 
                        tq = tq + "," + DiseaseRay(i, 1) '1. icd9_key()
                        tq = tq + "," + GetaKey("libicd9link").ToString.Trim + ")"
                        Try
                            Dim oAdapt As New OdbcCommand(tq, CarePlansConnection)
                            oAdapt.Transaction = CarePlansTrans
                            oAdapt.ExecuteNonQuery()
                        Catch ex As Exception
                            MsgBox("Unable to Insert into table libicd9link item  " + DiseaseRay(i, 0) + " : " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Execution Failed")
                        End Try
                        Exit For
                    End If
                Next
            End If
        Next
        If LinkedDiseases(0, 0) <> "" Then
            For k = 0 To LinkedDiseases.GetUpperBound(0)
                ItemFound = False
                Item_key = LinkedDiseases(k, 3)
                For i = 0 To Me.List3.CheckedItems.Count - 1
                    If LinkedDiseases(k, 0) = Me.List3.CheckedItems.Item(i) Then
                        ItemFound = True
                        Exit For
                    End If
                Next
                If Not ItemFound Then
                    tq = "Delete libcondlink where libicd9link_key =" + Item_key
                    Try
                        Dim oAdapt As New OdbcCommand(tq, CarePlansConnection)
                        oAdapt.Transaction = CarePlansTrans
                        oAdapt.ExecuteNonQuery()
                    Catch ex As Exception
                        MsgBox("Unable to delete from table libcondlink item  " + LinkedDiseases(k, 0) + " : " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Execution Failed")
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
        For k = 0 To Me.ListBox2.CheckedItems.Count - 1
            ItemFound = False
            For i = 0 To LinkedPlanningItems.GetUpperBound(0)
                If LinkedPlanningItems(i, 0) + Chr(9) + LinkedPlanningItems(i, 1) = Me.ListBox2.CheckedItems.Item(k) Then
                    ItemFound = True
                    Exit For
                End If
            Next
            If Not ItemFound Then
                For i = 0 To PlanningItemsRay.GetUpperBound(0)
                    If PlanningItemsRay(i, 0) + Chr(9) + PlanningItemsRay(i, 1) = Me.ListBox2.CheckedItems.Item(k) Then
                        tq = "Insert into libnplanlink (careplanlibkey, ncpp, libnplanlink _key) values ("
                        tq = tq + dsCarePlans.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(6).ToString.Trim '6. careplanlib_key 
                        tq = tq + "," + PlanningItemsRay(i, 2) 'ncpp_key
                        tq = tq + "," + GetaKey("libnplanlink").ToString.Trim + ")"
                        Try
                            Dim oAdapt As New OdbcCommand(tq, CarePlansConnection)
                            oAdapt.Transaction = CarePlansTrans
                            oAdapt.ExecuteNonQuery()
                        Catch ex As Exception
                            MsgBox("Unable to Insert into table libnplanlink item  " + PlanningItemsRay(i, 0) + " : " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Execution Failed")
                        End Try
                        Exit For
                    End If
                Next
            End If
        Next
        If LinkedPlanningItems(0, 0) <> "" Then
            For k = 0 To LinkedPlanningItems.GetUpperBound(0)
                ItemFound = False
                Item_key = LinkedPlanningItems(k, 4)
                For i = 0 To Me.ListBox2.CheckedItems.Count - 1
                    If LinkedPlanningItems(k, 0) + Chr(9) + LinkedPlanningItems(k, 1) = Me.ListBox2.CheckedItems.Item(i) Then
                        ItemFound = True
                        Exit For
                    End If
                Next
                If Not ItemFound Then
                    tq = "Delete libcondlink where libnplanlink_key =" + Item_key
                    Try
                        Dim oAdapt As New OdbcCommand(tq, CarePlansConnection)
                        oAdapt.Transaction = CarePlansTrans
                        oAdapt.ExecuteNonQuery()
                    Catch ex As Exception
                        MsgBox("Unable to delete from table libcondlink item  " + LinkedPlanningItems(k, 0) + " : " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Execution Failed")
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
        For k = 0 To Me.ListBox3.CheckedItems.Count - 1
            ItemFound = False
            For i = 0 To LinkedInterventions.GetUpperBound(0)
                If LinkedInterventions(i, 0) + Chr(9) + LinkedInterventions(i, 1) + Chr(9) + LinkedInterventions(i, 2) = Me.ListBox3.CheckedItems.Item(k) Then
                    ItemFound = True
                    Exit For
                End If
            Next
            If Not ItemFound Then
                For i = 0 To InterventionRay.GetUpperBound(0)
                    If InterventionRay(i, 0) + Chr(9) + InterventionRay(i, 1) + Chr(9) + InterventionRay(i, 2) = Me.ListBox3.CheckedItems.Item(k) Then
                        tq = "Insert into libnplanlink (careplanlibkey, nurseinterv_key, libnintervlink_key) values ("
                        tq = tq + dsCarePlans.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(6).ToString.Trim '6. careplanlib_key 
                        tq = tq + "," + InterventionRay(i, 3) 'nurseinterv_key
                        tq = tq + "," + GetaKey("libnintervlink").ToString.Trim + ")"
                        Try
                            Dim oAdapt As New OdbcCommand(tq, CarePlansConnection)
                            oAdapt.Transaction = CarePlansTrans
                            oAdapt.ExecuteNonQuery()
                        Catch ex As Exception
                            MsgBox("Unable to Insert into table libnplanlink item  " + InterventionRay(i, 0) + " : " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Execution Failed")
                        End Try
                        Exit For
                    End If
                Next
            End If
        Next
        If LinkedInterventions(0, 0) <> "" Then
            For k = 0 To LinkedInterventions.GetUpperBound(0)
                ItemFound = False
                Item_key = LinkedInterventions(k, 5)
                For i = 0 To Me.ListBox3.CheckedItems.Count - 1
                    If LinkedInterventions(k, 0) + Chr(9) + LinkedInterventions(k, 1) + Chr(9) + LinkedInterventions(i, 2) = Me.ListBox3.CheckedItems.Item(i) Then
                        ItemFound = True
                        Exit For
                    End If
                Next
                If Not ItemFound Then
                    tq = "Delete libnintervlink where libnintervlink_key =" + Item_key
                    Try
                        Dim oAdapt As New OdbcCommand(tq, CarePlansConnection)
                        oAdapt.Transaction = CarePlansTrans
                        oAdapt.ExecuteNonQuery()
                    Catch ex As Exception
                        MsgBox("Unable to delete from table libnplanlink item  " + LinkedInterventions(k, 0) + " : " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly, "Execution Failed")
                    End Try
                End If
            Next
        End If
    End Sub
    'Private Sub FormApply_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormApply.Click
    Protected Overrides Sub OnApplyClick(ByVal e As System.EventArgs)
        Try
            Me.BindingContext(dsCarePlans.Tables("careplans")).EndCurrentEdit()
            dacareplans.Update(dscareplans.Tables("careplans"))
        Catch ex As Exception
            MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OKOnly)
        End Try
        Try
            careplansTrans.Commit()
            careplansTransCommitted = True
        Catch ex As Exception
            MsgBox("Unable to save careplans changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
        End Try
        dscareplans.Tables("careplans").Rows(DataGrid1.CurrentRowIndex).AcceptChanges()

        dropconn(careplansConnection)
        dsCarePlans.Clear()
        GetCarePlanData()


    End Sub

    'Private Sub FormOK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormOK.Click
    Protected Overrides Sub OnOkClick(ByVal e As System.EventArgs)
        If fromcareplan Then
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
                '.dscareplans.tables(0).rows(.datagrid1.currentrowindex)(0) = Me.dsCarePlans.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(0)
                '.dscareplans.tables(0).rows(.datagrid1.currentrowindex)(5) = Me.dsCarePlans.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(1)
                '.dscareplans.tables(0).rows(.datagrid1.currentrowindex)(6) = Me.dsCarePlans.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(2)
                '.dscareplans.tables(0).rows(.datagrid1.currentrowindex)(7) = Me.dsCarePlans.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(3)
                '.dscareplans.tables(0).rows(.datagrid1.currentrowindex)(8) = Me.dsCarePlans.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(4)
                '.dscareplans.tables(0).rows(.datagrid1.currentrowindex)(9) = Me.dsCarePlans.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(7)
                '.dscareplans.tables(0).rows(.datagrid1.currentrowindex)(14) = Me.dsCarePlans.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(6)
                Dim Tcareplanname As String
                Dim Tdiagnosis As String
                Dim Tsubjectivedata As String
                Dim Tobjectivedata As String
                Dim Tetiology As String
                Dim Tevaluation As String
                Dim Tcareplanlib_key As Integer

                Tcareplanname = Me.dsCarePlans.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(0)
                Tdiagnosis = Me.dsCarePlans.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(1)
                Tsubjectivedata = Me.dsCarePlans.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(2)
                Tobjectivedata = Me.dsCarePlans.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(3)
                Tetiology = Me.dsCarePlans.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(4)
                Tevaluation = Me.dsCarePlans.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(5)
                Tcareplanlib_key = Me.dsCarePlans.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(6)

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
                Me.BindingContext(dsCarePlans.Tables("careplans")).EndCurrentEdit()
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
            dsCarePlans.Tables("careplans").Rows(DataGrid1.CurrentRowIndex).AcceptChanges()
        End If
        MyBase.OnOkClick(e)
    End Sub

    'Private Sub FormCancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormCancel.Click
    Protected Overrides Sub OnCancelClick(ByVal e As System.EventArgs)
        If fromcareplan Then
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

        MyBase.OnCancelClick(e)
    End Sub

    Private Sub DataGrid1_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid1.CurrentCellChanged
        Me.BindingContext(dsCarePlans.Tables("CarePlans")).EndCurrentEdit()
        daCarePlans.Update(dsCarePlans.Tables("CarePlans"))
        LoadComponents()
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
    Private Sub g1OK_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1Ok.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub
    Private Sub g1Cancel_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1Cancel.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub Edit1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Edit1.GotFocus
        MyBase.btnSpellChkr.Enabled = True
        TextToCheck = Me.Edit1.Text
        ControlBeingChecked = Me.Edit1
    End Sub

    Private Sub Edit3_TextChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Edit3.TextChanged
        MyBase.btnSpellChkr.Enabled = True
        TextToCheck = Me.Edit3.Text
        ControlBeingChecked = Me.Edit3
    End Sub

    Private Sub Edit5_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Edit5.GotFocus
        MyBase.btnSpellChkr.Enabled = True
        TextToCheck = Me.Edit5.Text
        ControlBeingChecked = Me.Edit5
    End Sub

    Private Sub Edit2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Edit2.GotFocus
        MyBase.btnSpellChkr.Enabled = True
        TextToCheck = Me.Edit2.Text
        ControlBeingChecked = Me.Edit2
    End Sub

    Private Sub Edit4_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Edit4.GotFocus
        MyBase.btnSpellChkr.Enabled = True
        TextToCheck = Me.Edit4.Text
        ControlBeingChecked = Me.Edit4
    End Sub

    Private Sub List1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles List1.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub List3_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles List3.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub ListBox2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles ListBox2.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Private Sub ListBox3_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles ListBox3.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub
End Class
