Imports System.Data.Odbc
Imports System.IO
Imports System.Reflection
Public Class cusBehaviorNCPComponentLib

    Friend WithEvents oMainForm As PPSDotNet.Form1
    Private oNCPcomponentLib As cntNCPComponentLib

    'Data Adapters
    Friend daGetRays As New OdbcDataAdapter
    Friend daConditions As New OdbcDataAdapter
    Friend daICD9 As New OdbcDataAdapter
    'Friend daComponents As New OdbcDataAdapter
    Friend daPlanItems As New OdbcDataAdapter
    Friend daInterventions As New OdbcDataAdapter

    'Data Sets
    Friend dsGetRays As New DataSet
    Friend dsConditions As New DataSet
    Friend dsICD9 As New DataSet
    'Friend dsComponents As New DataSet
    Friend dsPlanItems As New DataSet
    Friend dsInterventions As New DataSet

    'Connections
    Private GetRaysConnection As New OdbcConnection(strconn)
    Private ConditionsConnection As New OdbcConnection(strconn)
    Private ICD9Connection As New OdbcConnection(strconn)
    'Private ComponentsConnection As New OdbcConnection(strconn)
    Private PlanItemsConnection As New OdbcConnection(strconn)
    Private InterventionsConnection As New OdbcConnection(strconn)

    'ODBC Commands
    Private GetRaysCmd As OdbcCommand
    Private ConditionsCmd As OdbcCommand
    Private ICD9Cmd As OdbcCommand
    'Private ComponentsCmd As OdbcCommand
    Private PlanItemsCmd As OdbcCommand
    Private InterventionsCmd As OdbcCommand

    'ODBC Transactions
    Private GetRaysTrans As OdbcTransaction
    Private ConditionsTrans As OdbcTransaction
    Private ICD9Trans As OdbcTransaction
    'Private ComponentsTrans As OdbcTransaction
    Private PlanItemsTrans As OdbcTransaction
    Private InterventionsTrans As OdbcTransaction

    'Transaction Flags
    Private InterventionsTransCommitted As Boolean
    Private ComponentsTransCommitted As Boolean
    Private ConditionsTransCommitted As Boolean
    Private ICD9TransCommitted As Boolean
    Private PlanItemsTransCommitted As Boolean

    Private CanInsertInterventions As Boolean
    Private CanEditInterventions As Boolean
    Private CanDeleteInterventions As Boolean
    Private CanInsertConditions As Boolean
    Private CanEditConditions As Boolean
    Private CanDeleteConditions As Boolean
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
    Private lFirstTime As Boolean = True


    Private IntervTypeRay(2) As String
    Private ItemTypeRay(4) As String
    Private Activegroup As String = ""
    Private trainobjray(0, 1)
    Private TrainObjTable As New DataTable
    Private DosageRay(0) As String
    Private MedsRay(0) As String
    Private RouteRay(0) As String
    Private FreqRay(0) As String
    Private AllStaffTable As New DataTable
    Private DisciplineRay(0) As String
    Private InInit As Boolean

    Friend Sub ActionOnNCPComponentLib_Load(ByRef oCtrl As cntNCPComponentLib, ByRef oForm As PPSDotNet.Form1)

        InInit = True
        oNCPcomponentLib = oCtrl
        oMainForm = oForm

        ' Bind the various container controls 
        ' to procedures of this class
        '------------------------------------
        PerformLogicBindings()

        If lFirstTime Then
            lFirstTime = False

            LoadRays()
            LoadConditionsData()
            LoadICD9Data()
            LoadInterventionData()
            LoadPlanningItemsData()
            FormatContainer()
        Else
            StartConditionsTransaction()
            StartICD9Transaction()
            StartInterventionsTransaction()
            StartPlanningItemsTransaction()
        End If

        oNCPcomponentLib.Visible = True


    End Sub 'ActionOnNCPComponentLib_Load

    Private Sub FormatContainer()

        With oNCPcomponentLib
            .Visible = False

            IntervTypeRay(0) = "HealthEd"
            IntervTypeRay(1) = "Observation"
            IntervTypeRay(2) = "Treatment"
            ItemTypeRay(0) = "AD"
            ItemTypeRay(1) = "GD"
            ItemTypeRay(2) = "Rx"
            ItemTypeRay(3) = "SO"
            ItemTypeRay(4) = "TO"

            CanInsertConditions = permitted("conditionslib", "Insert")
            CanEditConditions = permitted("conditionslib", "Update")
            CanDeleteConditions = permitted("conditionslib", "Delete")

            CanInsertComponents = permitted("Components", "Insert")
            CanEditComponents = permitted("Components", "Update")
            CanDeleteComponents = permitted("Components", "Delete")

            CanInsertICD9 = permitted("icd9", "Insert")
            CanEditICD9 = permitted("icd9", "Update")
            CanDeleteICD9 = permitted("icd9", "Delete")

            CanInsertPlanItems = permitted("ncpplanninglib", "Insert")
            CanEditPlanItems = permitted("ncpplanninglib", "Update")
            CanDeletePlanItems = permitted("ncpplanninglib", "Delete")

            CanInsertInterventions = permitted("nurseintervlib", "Insert")
            CanEditInterventions = permitted("nurseintervlib", "Update")
            CanDeleteInterventions = permitted("nurseintervlib", "Delete")

            InterventionsTransCommitted = True
            ComponentsTransCommitted = True
            ConditionsTransCommitted = True
            ICD9TransCommitted = True
            PlanItemsTransCommitted = True


            .Text = ReferToCP + " Component Library"
            'If fromcareplan Then
            '    thisform.WindowType = 1
            '    If careplanform.pagenbr = 5 Then
            '        '* Interventions
            '        thisform.pageframe1.page2.SetFocus()
            '        si = ascan(thisform.pageframe1.page2.gsel1.dataray, careplanform.itemkey, 1, 0, 31, 8)
            '        thisform.pageframe1.page2.gsel1.list.ListIndex = si
            '        thisform.pageframe1.page2.gsel1.list.InteractiveChange()
            '    ElseIf careplanform.pagenbr = 4 Then
            '        '* Diseases
            '        thisform.pageframe1.page1.SetFocus()
            '        si = ascan(thisform.pageframe1.page1.gsel2.dataray, careplanform.itemkey, 1, 0, 6, 8)
            '        thisform.pageframe1.page1.gsel2.list.ListIndex = si
            '        thisform.pageframe1.page1.gsel2.list.InteractiveChange()
            '    ElseIf careplanform.pagenbr = 3 Then
            '        '* Planning Items
            '        thisform.pageframe1.page3.SetFocus()
            '        si = ascan(thisform.pageframe1.page2.gsel1.dataray, careplanform.itemkey, 1, 0, 3, 8)
            '        thisform.pageframe1.page3.gsel1.list.ListIndex = si
            '        thisform.pageframe1.page3.gsel1.list.InteractiveChange()
            '    ElseIf careplanform.pagenbr = 2 Then
            '        '* Conditions
            '        thisform.pageframe1.page1.SetFocus()
            '        si = ascan(thisform.pageframe1.page1.gsel1.dataray, careplanform.itemkey, 1, 0, 3, 8)
            '        thisform.pageframe1.page1.gsel1.list.ListIndex = si
            '        thisform.pageframe1.page1.gsel1.list.InteractiveChange()
            '        endcase()
            '    End If

            .GDgroup.Visible = True
            .TOgroup.Visible = False
            .SOgroup.Visible = False
            .ADgroup.Visible = False
            .RXgroup.Visible = False


            'condition, 
            'condtype, 
            'condition_key 
            .Gsel1.DataGrid.DataSource = dsConditions
            .Gsel1.DataGrid.DataMember = "Conditions"
            Dim ts1 As New DataGridTableStyle
            ts1.MappingName = "Conditions"

            FormatGsel("Conditions", .GSel1)

            Dim myDataCol As New DataGridTextBoxColumn
            With ts1.GridColumnStyles
                ts1.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(0)
                    .HeaderText = "Conditions"
                    .MappingName = "condition"
                    .Width = 0.9 * oNCPcomponentLib.Gsel1.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts1.GridColumnStyles.Add(myDataCol)
                oNCPcomponentLib.Gsel1.DataGrid.TableStyles.Add(ts1)
            End With
            .Gsel1.DataGrid.CaptionVisible = False
            .Gsel1.gInsert.Enabled = CanInsertConditions
            .Gsel1.gEdit.Enabled = CanEditConditions
            .Gsel1.gDelete.Enabled = CanDeleteConditions
            .Gsel1.gInsert.Visible = True
            .Gsel1.gEdit.Visible = True
            .Gsel1.gDelete.Visible = True
            .Gsel1.gOK.Visible = False
            .Gsel1.gCancel.Visible = False
            .Gsel1.DataGrid.ReadOnly = True
            .Gsel1.DataGrid.AllowNavigation = True


            '0. title, 
            '1. code, 
            '2. type, 
            '3. medtype, 
            '4. icd9_key 
            .Gsel2.DataGrid.DataSource = dsICD9
            .Gsel2.DataGrid.DataMember = "ICD9"
            Dim ts2 As New DataGridTableStyle
            ts2.MappingName = "ICD9"

            FormatGsel("ICD9", .GSel2)

            Dim myDataCol2 As New DataGridTextBoxColumn
            With ts2.GridColumnStyles
                ts2.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(0)
                    .HeaderText = "Title"
                    .MappingName = "title"
                    .Width = 0.3 * oNCPcomponentLib.Gsel2.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts2.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(1)
                    .HeaderText = "Code"
                    .MappingName = "code"
                    .Width = 0.15 * oNCPcomponentLib.Gsel2.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts2.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(2)
                    .HeaderText = "Type"
                    .MappingName = "type"
                    .Width = 0.3 * oNCPcomponentLib.Gsel2.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts2.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(3)
                    .HeaderText = "Medication Type"
                    .MappingName = "medtype"
                    .Width = 0.15 * oNCPcomponentLib.Gsel2.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts2.GridColumnStyles.Add(myDataCol2)
                oNCPcomponentLib.Gsel2.DataGrid.TableStyles.Add(ts2)
            End With
            .Gsel2.DataGrid.CaptionVisible = True
            .Gsel2.DataGrid.CaptionText = "Diseases"
            .Gsel2.gInsert.Enabled = CanInsertICD9
            .Gsel2.gEdit.Enabled = CanEditICD9
            .Gsel2.gDelete.Enabled = CanDeleteICD9
            .Gsel2.gInsert.Visible = True
            .Gsel2.gEdit.Visible = True
            .Gsel2.gDelete.Visible = True
            .Gsel2.gOK.Visible = False
            .Gsel2.gCancel.Visible = False
            .Gsel2.DataGrid.ReadOnly = True
            .Gsel2.DataGrid.AllowNavigation = True


            .Gsel3.DataGrid.DataSource = dsInterventions
            .Gsel3.DataGrid.DataMember = "Interventions"
            Dim ts3 As New DataGridTableStyle
            ts3.MappingName = "Interventions"

            FormatGsel("Interventions", .GSel3)

            ts3.PreferredRowHeight = 30
            ' 0. shortdesc, 
            ' 1. intervtype, 
            ' 2. linktype, 
            ' 3. so_instruct, 
            ' 4. so_notes, 
            ' 5. so_cyclemon, 
            ' 6. so_cycleday, 
            ' 7. so_title, 
            ' 8. so_resp_key, 
            ' 9. so_discipline, 
            '10. so_signoff, 
            '11. medication, 
            '12. dosage, 
            '13. route, 
            '14. frequency, 
            '15. psychotrop, 
            '16. antidepress, 
            '17. seffects, 
            '18. rx_notes, 
            '19. devicetype, 
            '20. domainn, 
            '21. namenumber, 
            '22. replaclife, 
            '23. mainttype, 
            '24. maintsched, 
            '25. how2get1, 
            '26. signoff_cyclemon, 
            '27. signoff_cycleday, 
            '28. trainobj_linkkey, 
            '29. intervention, 
            '30. nurseinterv_key 
            Dim myDataCol3 As New DataGridTextBoxColumn
            With ts3.GridColumnStyles
                ts3.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(0)
                    .HeaderText = "Interventions Name"
                    .MappingName = "shortdesc"
                    .Width = 0.55 * oNCPcomponentLib.Gsel3.DataGrid.Width
                    .NullText = String.Empty
                End With
                Dim myDataCol5 As New DataGridComboBoxColumn
                myDataCol5.ComboBox.Name = "IntervType"
                Dim z As Integer
                For z = 0 To IntervTypeRay.GetUpperBound(0)
                    myDataCol5.ComboBox.Items.Add(IntervTypeRay(z))
                Next
                myDataCol5.ComboBox.Height = (0.5 * myDataCol5.ComboBox.Height) + myDataCol5.ComboBox.Height
                myDataCol5.ComboBox.Width = 0.24 * oNCPcomponentLib.Gsel3.DataGrid.Width
                ts3.GridColumnStyles.Add(myDataCol5)
                With .Item(1)
                    .MappingName = "intervtype"
                    .HeaderText = "intervtype"
                    .Width = 0.25 * oNCPcomponentLib.Gsel1.DataGrid.Width '150
                    .NullText = String.Empty
                End With
                'ts3.GridColumnStyles.Add(New DataGridTextBoxColumn)
                'With .Item(1)
                '    .HeaderText = "intervtype"
                '    .MappingName = "intervtype"
                '    .Width = 0.25 * .Gsel3.DataGrid.Width
                '    .NullText = String.Empty
                'End With
                Dim myDataCol6 As New DataGridComboBoxColumn
                myDataCol6.ComboBox.Name = "IntervType"
                For z = 0 To ItemTypeRay.GetUpperBound(0)
                    myDataCol6.ComboBox.Items.Add(ItemTypeRay(z))
                Next
                myDataCol6.ComboBox.Height = (0.5 * myDataCol6.ComboBox.Height) + myDataCol6.ComboBox.Height
                myDataCol6.ComboBox.Width = 0.09 * oNCPcomponentLib.Gsel3.DataGrid.Width
                ts3.GridColumnStyles.Add(myDataCol6)
                With .Item(2)
                    .MappingName = "linktype"
                    .HeaderText = "Item"
                    .Width = 0.1 * oNCPcomponentLib.Gsel3.DataGrid.Width '150
                    .NullText = String.Empty
                End With
                'ts3.GridColumnStyles.Add(New DataGridTextBoxColumn)
                'With .Item(2)
                '    .HeaderText = "Item"
                '    .MappingName = "linktype"
                '    .Width = 0.1 * .Gsel3.DataGrid.Width
                '    .NullText = String.Empty
                'End With
                ts3.GridColumnStyles.Add(myDataCol3)
                oNCPcomponentLib.Gsel3.DataGrid.TableStyles.Add(ts3)
            End With
            .Gsel3.DataGrid.CaptionVisible = False
            .Gsel3.gInsert.Enabled = CanInsertInterventions
            .Gsel3.gEdit.Enabled = CanEditInterventions
            .Gsel3.gDelete.Enabled = CanDeleteInterventions
            .Gsel3.gInsert.Visible = True
            .Gsel3.gEdit.Visible = True
            .Gsel3.gDelete.Visible = True
            .Gsel3.gOK.Visible = False
            .Gsel3.gCancel.Visible = False
            ' 0. shortdesc, 
            ' 1. intervtype, 
            ' 2. linktype, 
            .Text1.DataBindings.Add("Text", dsInterventions, "Interventions.so_instruct") ' 3. so_instruct, 
            .Text2.DataBindings.Add("Text", dsInterventions, "Interventions.so_notes") ' 4. so_notes, 
            ' 5. so_cyclemon, 
            ' 6. so_cycleday, 
            .Text3.DataBindings.Add("Text", dsInterventions, "Interventions.so_title") ' 7. so_title, 
            .Combo1.DataSource = AllStaffTable ' 8. so_resp_key, 
            .Combo1.DisplayMember = "StaffName"
            .Combo1.ValueMember = "StaffKey"
            '.Combo1.DataBindings.Add("Text", dsInterventions, "Interventions.so_resp_key")
            .Pikfly1.DataBindings.Add("Text", dsInterventions, "Interventions.so_discipline") ' 9. so_discipline, 
            .Check1.DataBindings.Add("Checked", dsInterventions, "Interventions.so_signoff") '10. so_signoff, 
            .medicine_Combo.DataBindings.Add("Text", dsInterventions, "Interventions.medication") '11. medication, 
            .dosage_Combo.DataBindings.Add("Text", dsInterventions, "Interventions.dosage") '12. dosage, 
            .route_Combo.DataBindings.Add("Text", dsInterventions, "Interventions.route") '13. route, 
            .med_freq_Combo.DataBindings.Add("Text", dsInterventions, "Interventions.frequency") '14. frequency, 
            .psych_Check.DataBindings.Add("Checked", dsInterventions, "Interventions.psychotrop") '15. psychotrop, 
            .Check2.DataBindings.Add("Checked", dsInterventions, "Interventions.antidepress") '16. antidepress, 
            .seffects_Edit.DataBindings.Add("Text", dsInterventions, "Interventions.seffects") '17. seffects, 
            .med_notes_Edit.DataBindings.Add("Text", dsInterventions, "Interventions.rx_notes") '18. rx_notes, 
            .DeviceType_Text.DataBindings.Add("Text", dsInterventions, "Interventions.devicetype") '19. devicetype, 
            .Domain_Combo.DataBindings.Add("Text", dsInterventions, "Interventions.domainn") '20. domainn, 
            .NameNumber_Text.DataBindings.Add("Text", dsInterventions, "Interventions.namenumber") '21. namenumber, 
            .ReplacLife_Text.DataBindings.Add("Text", dsInterventions, "Interventions.replaclife") '22. replaclife, 
            .MainType_Text.DataBindings.Add("Text", dsInterventions, "Interventions.mainttype") '23. mainttype, 
            .MaintSched_Text.DataBindings.Add("Text", dsInterventions, "Interventions.maintsched") '24. maintsched, 
            .how2get1_Edit.DataBindings.Add("Text", dsInterventions, "Interventions.how2get1") '25. how2get1, 
            '26. signoff_cyclemon, 
            '27. signoff_cycleday, 
            '28. trainobj_linkkey, 
            .Edit1.DataBindings.Add("Text", dsInterventions, "Interventions.intervention") '29. intervention, 
            '30. nurseinterv_key 
            Dim k As Integer
            For k = 0 To allStaff.GetUpperBound(0)
                If allStaff(k).StaffKey = dsInterventions.Tables(0).Rows(.Gsel2.DataGrid.CurrentRowIndex)(8) Then
                    .Combo1.Text = allStaff(k).StaffName
                    Exit For
                End If
            Next
            ShowInterventionsFields()
            InterventionsEnabler(False)
            .Combo6.DataSource = TrainObjTable
            .Combo6.DisplayMember = "progdesc"


            .Gsel4.DataGrid.DataSource = dsPlanItems
            .Gsel4.DataGrid.DataMember = "PlanItems"
            Dim ts4 As New DataGridTableStyle
            ts4.MappingName = "PlanItems"

            FormatGsel("PlanItems", .GSel4)

            Dim myDataCol4 As New DataGridTextBoxColumn
            With ts4.GridColumnStyles
                ts4.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(0)
                    .HeaderText = "Need"
                    .MappingName = "need"
                    .Width = 0.49 * oNCPcomponentLib.Gsel4.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts4.GridColumnStyles.Add(New DataGridTextBoxColumn)
                With .Item(1)
                    .HeaderText = "Goal"
                    .MappingName = "goals"
                    .Width = 0.49 * oNCPcomponentLib.Gsel4.DataGrid.Width
                    .NullText = String.Empty
                End With
                ts4.GridColumnStyles.Add(myDataCol4)
                oNCPcomponentLib.Gsel4.DataGrid.TableStyles.Add(ts4)
            End With
            .Gsel4.DataGrid.CaptionVisible = True
            .Gsel4.DataGrid.CaptionText = "Planning"
            .Gsel4.gInsert.Enabled = CanInsertPlanItems
            .Gsel4.gEdit.Enabled = CanEditPlanItems
            .Gsel4.gDelete.Enabled = CanDeletePlanItems
            .Gsel4.gInsert.Visible = True
            .Gsel4.gEdit.Visible = True
            .Gsel4.gDelete.Visible = True
            .Gsel4.gOK.Visible = False
            .Gsel4.gCancel.Visible = False
            .Gsel4.DataGrid.ReadOnly = True
            .Gsel4.DataGrid.AllowNavigation = True
            InInit = False
        End With 'oNCPcomponentLib
    End Sub
    Private Sub InterventionsEnabler(ByRef param As Boolean)

        With oNCPcomponentLib
            .Gsel3.DataGrid.ReadOnly = Not param
            .Gsel3.DataGrid.AllowNavigation = Not param
            Dim ctrl As Control
            Dim childCtrl As Control
            For Each ctrl In .Gsel3.DataGrid.Controls
                ctrl.Enabled = param
                If ctrl.HasChildren Then
                    For Each childCtrl In ctrl.Controls
                        childCtrl.Enabled = param
                    Next
                End If
                ctrl.BackColor = System.Drawing.Color.White
                ctrl.ForeColor = System.Drawing.Color.Black
            Next
            .medicine_Combo.Enabled = Not param
            .dosage_Combo.Enabled = Not param
            .route_Combo.Enabled = Not param
            .med_freq_Combo.Enabled = Not param
            .psych_Check.Enabled = Not param
            .Check2.Enabled = Not param
            .seffects_Edit.Enabled = Not param
            .med_notes_Edit.Enabled = Not param
            .NameNumber_Text.Enabled = Not param
            .DeviceType_Text.Enabled = Not param
            .Domain_Combo.Enabled = Not param
            .ReplacLife_Text.Enabled = Not param
            .MainType_Text.Enabled = Not param
            .MaintSched_Text.Enabled = Not param
            .how2get1_Edit.Enabled = Not param
            .Text3.Enabled = Not param
            .Text1.Enabled = Not param
            .Text2.Enabled = Not param
            .Combo1.Enabled = Not param
            .Combo2.Enabled = Not param
            .Combo3.Enabled = Not param
            .Combo4.Enabled = Not param
            .Pikfly1.Enabled = Not param
            .Spinner1.Enabled = Not param
            .Spinner2.Enabled = Not param
            .Check1.Enabled = Not param
            .Combo6.Enabled = Not param
            .Command1.Enabled = Not param
            .Command2.Enabled = Not param
            If Activegroup = "TO" Then
                .Combo6.Enabled = param
                .Command1.Enabled = param
                .Command2.Enabled = param
            ElseIf Activegroup = "SO" Then
                .Text3.Enabled = param
                .Text1.Enabled = param
                .Text2.Enabled = param
                .Combo1.Enabled = param
                .Combo2.Enabled = param
                .Combo3.Enabled = param
                .Combo4.Enabled = param
                .Pikfly1.Enabled = param
                .Spinner1.Enabled = param
                .Spinner2.Enabled = param
                .Check1.Enabled = param
            ElseIf Activegroup = "AD" Then
                .NameNumber_Text.Enabled = param
                .DeviceType_Text.Enabled = param
                .Domain_Combo.Enabled = param
                .ReplacLife_Text.Enabled = param
                .MainType_Text.Enabled = param
                .MaintSched_Text.Enabled = param
                .how2get1_Edit.Enabled = param
            ElseIf Activegroup = "Rx" Then
                .medicine_Combo.Enabled = param
                .dosage_Combo.Enabled = param
                .route_Combo.Enabled = param
                .med_freq_Combo.Enabled = param
                .psych_Check.Enabled = param
                .Check2.Enabled = param
                .seffects_Edit.Enabled = param
                .med_notes_Edit.Enabled = param
            End If
        End With 'oNCPcomponentLib
    End Sub

    Private Overloads Sub ShowInterventionsFields(ByRef type As String)

        With oNCPcomponentLib
            If type = "AD" Then
                'AD
                '.ADgroup.BringToFront()
                .GDgroup.Visible = False
                .TOgroup.Visible = False
                .SOgroup.Visible = False
                .ADgroup.Visible = True
                .RXgroup.Visible = False
                Activegroup = "AD"
            ElseIf type = "SO" Then
                'SO
                '.SOgroup.BringToFront()
                .GDgroup.Visible = False
                .TOgroup.Visible = False
                .SOgroup.Visible = True
                .ADgroup.Visible = False
                .RXgroup.Visible = False
                Activegroup = "SO"
            ElseIf type = "TO" Then
                'TO
                '.TOgroup.BringToFront()
                .GDgroup.Visible = False
                .TOgroup.Visible = True
                .SOgroup.Visible = False
                .ADgroup.Visible = False
                .RXgroup.Visible = False
                Activegroup = "TO"
                Dim z As Integer
                For z = 0 To trainobjray.GetUpperBound(0)
                    If trainobjray(z, 1) = dsInterventions.Tables(0).Rows(IIf(.Gsel3.DataGrid.CurrentRowIndex >= 0, .Gsel3.DataGrid.CurrentRowIndex, 0))(28) Then
                        .Combo6.SelectedIndex = z
                        Exit For
                    End If
                Next
            ElseIf type = "Rx" Then
                'Rx
                '.RXgroup.BringToFront()
                .GDgroup.Visible = False
                .TOgroup.Visible = False
                .SOgroup.Visible = False
                .ADgroup.Visible = False
                .RXgroup.Visible = True
                Activegroup = "Rx"
            Else
                '.GDgroup.BringToFront()
                .GDgroup.Visible = True
                .TOgroup.Visible = False
                .SOgroup.Visible = False
                .ADgroup.Visible = False
                .RXgroup.Visible = False
                Activegroup = "GD"
            End If
        End With 'oNCPcomponentLib

    End Sub
    Private Overloads Sub ShowInterventionsFields()

        With oNCPcomponentLib
            If dsInterventions.Tables(0).Rows.Count >= 0 Then
                ShowInterventionsFields(dsInterventions.Tables(0).Rows(IIf(.Gsel3.DataGrid.CurrentRowIndex >= 0, .Gsel3.DataGrid.CurrentRowIndex, 0))(2).trim)
            Else
                '.GDgroup.BringToFront()
                .GDgroup.Visible = True
                .TOgroup.Visible = False
                .SOgroup.Visible = False
                .ADgroup.Visible = False
                .RXgroup.Visible = False
                Activegroup = "GD"
            End If
        End With 'oNCPcomponentLib

    End Sub
    Private Sub done_cycleme()

        With oNCPcomponentLib
            If dsInterventions.Tables(0).Rows.Count = 0 Then '.gsel1.rowcount = 0 Then
                .Combo4.Text = ""
                .Spinner2.Visible = True
                .Combo5.Visible = True
                .Combo4.Items.Clear()
                .Combo4.Items.Add("Every")
                .Combo4.Items.Add("As Necessary")
                .Combo4.Items.Add("Once")
                .Combo5.Items.Clear()
                .Combo5.Items.Add("Month")
                .Combo5.Items.Add("Months")
                .Combo5.Items.Add("Day")
                .Combo5.Items.Add("Days")
                .Combo5.Text = ""
            ElseIf dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(5) = -1 And dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(6) = -1 Then '    elseif .gsel1.dataray[.gsel1.list.listindex,6]=-1 and .gsel1.dataray[.gsel1.list.listindex,7]=-1
                .Combo4.Text = "As Necessary"
                .Spinner2.Visible = False
                .Combo5.Visible = False
            ElseIf .Combo4.Text = "Every" Then
                .Spinner2.Visible = True
                .Combo5.Visible = True
                If dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(5) > 0 And dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(6) = 0 Then '      if .gsel1.dataray[.gsel1.list.listindex,6]>0 and .gsel1.dataray[.gsel1.list.listindex,7]=0
                    .Spinner2.Value = dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(5)
                    If dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(5) = 1 Then
                        .Combo5.Items.Clear()
                        .Combo5.Items.Add("Day")
                        .Combo5.Items.Add("Day")
                        .Combo5.Text = "Month"
                    Else
                        .Combo5.Items.Clear()
                        .Combo5.Items.Add("Days")
                        .Combo5.Items.Add("Days")
                        .Combo5.Text = "Months"
                    End If
                End If
                If dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(6) > 0 And dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(5) = 0 Then '      if .gsel1.dataray[.gsel1.list.listindex,7]>0 and .gsel1.dataray[.gsel1.list.listindex,6]=0
                    .Spinner2.Value = dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(6)
                    If dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(6) = 1 Then
                        .Combo5.Items.Clear()
                        .Combo5.Items.Add("Day")
                        .Combo5.Items.Add("Day")
                        .Combo5.Text = "Day"
                    Else
                        .Combo5.Items.Clear()
                        .Combo5.Items.Add("Months")
                        .Combo5.Items.Add("Days")
                        .Combo5.Text = "Days"
                    End If
                End If
            ElseIf dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(5) = 0 And dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(6) > 0 Then
                .Combo4.Text = "Every"
                .Spinner2.Visible = True
                .Spinner2.Value = dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(6)
                .Combo5.Visible = True
                If dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(6) = 1 Then
                    .Combo5.Items.Clear()
                    .Combo5.Items.Add("Month")
                    .Combo5.Items.Add("Day")
                    .Combo5.Text = "Day"
                Else
                    .Combo5.Items.Clear()
                    .Combo5.Items.Add("Months")
                    .Combo5.Items.Add("Days")
                    .Combo5.Text = "Days"
                End If
            ElseIf dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(6) = 0 And dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(5) = 0 Then
                .Combo4.Text = "Once"
                .Spinner2.Visible = False
                .Combo5.Visible = False
            Else
                .Combo4.Text = ""
                .Spinner2.Visible = True
                .Spinner2.Value = 12
                .Combo5.Visible = True
                .Combo4.Items.Clear()
                .Combo4.Items.Add("Every")
                .Combo4.Items.Add("As Necessary")
                .Combo4.Items.Add("Once")
                .Combo5.Items.Clear()
                .Combo5.Items.Add("Month")
                .Combo5.Items.Add("Months")
                .Combo5.Items.Add("Day")
                .Combo5.Items.Add("Days")
                .Combo5.Text = ""
            End If
        End With 'oNCPcomponentLib

    End Sub
    Private Sub done_cyclerefresh()

        With oNCPcomponentLib
            If .Combo4.Text = "Every" Then
                .Spinner2.Visible = True
                .Combo5.Visible = True
                If .Spinner2.Value = 0 Then
                    .Spinner2.Value = 12
                End If
                If .Combo5.Text = "Day" Or .Combo5.Text = "Days" Then
                    dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(6) = .Spinner2.Value
                    dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(5) = 0
                Else
                    dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(5) = .Spinner2.Value
                    dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(6) = 0
                End If
            ElseIf .Combo4.Text = "As Necessary" Then
                .Spinner2.Visible = False
                .Combo5.Visible = False
                dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(6) = -1
                dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(5) = -1
            ElseIf .Combo4.Text = "Once" Then
                .Spinner2.Visible = False
                .Combo5.Visible = False
                dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(6) = 0
                dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(5) = 0
            End If
        End With 'oNCPcomponentLib

    End Sub
    Private Sub signoff_cycleme()

        With oNCPcomponentLib
            If dsInterventions.Tables(0).Rows.Count = 0 Then '.gsel1.rowcount=0
                .Combo2.Text = ""
                .Spinner1.Visible = True
                .Combo3.Visible = True
                .Combo2.Items.Clear()
                .Combo2.Items.Add("Every")
                .Combo2.Items.Add("As Necessary")
                .Combo2.Items.Add("Once")
                .Combo3.Items.Clear()
                .Combo3.Items.Add("Month")
                .Combo3.Items.Add("Months")
                .Combo3.Items.Add("Day")
                .Combo3.Items.Add("Days")
                .Combo3.Text = ""
            ElseIf dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(26) = -1 And dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(27) = -1 Then '    elseif .gsel1.dataray[.gsel1.list.listindex,27]=-1 and .gsel1.dataray[.gsel1.list.listindex,28]=-1
                .Combo2.Text = "As Necessary"
                .Spinner1.Visible = False
                .Combo3.Visible = False
            ElseIf .Combo2.Text = "Every" Then
                .Spinner1.Visible = True
                .Combo3.Visible = True
                If dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(26) > 0 And dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(27) = 0 Then
                    .Spinner1.Value = dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(26)
                    If dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(26) = 1 Then
                        .Combo3.Items.Clear()
                        .Combo3.Items.Add("Month")
                        .Combo3.Items.Add("Day")
                        .Combo3.Text = "Month"
                    Else
                        .Combo3.Items.Clear()
                        .Combo3.Items.Add("Months")
                        .Combo3.Items.Add("Days")
                        .Combo3.Text = "Months"
                    End If
                End If
                If dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(27) > 0 And dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(26) = 0 Then
                    .Spinner1.Value = dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(27)
                    If dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(27) = 1 Then
                        .Combo3.Items.Clear()
                        .Combo3.Items.Add("Month")
                        .Combo3.Items.Add("Day")
                        .Combo3.Text = "Day"
                    Else
                        .Combo3.Items.Clear()
                        .Combo3.Items.Add("Months")
                        .Combo3.Items.Add("Days")
                        .Combo3.Text = "Days"
                    End If
                End If
            ElseIf dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(26) = 0 And dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(27) > 0 Then
                .Combo2.Text = "Every"
                .Spinner1.Visible = True
                .Spinner1.Value = dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(27)
                .Combo3.Visible = True
                If dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(27) = 1 Then
                    .Combo3.Items.Clear()
                    .Combo3.Items.Add("Month")
                    .Combo3.Items.Add("Day")
                    .Combo3.Text = "Day"
                Else
                    .Combo3.Items.Clear()
                    .Combo3.Items.Add("Months")
                    .Combo3.Items.Add("Days")
                    .Combo3.Text = "Days"
                End If
            ElseIf dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(27) = 0 And dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(26) = 0 Then
                .Combo2.Text = "Once"
                .Spinner1.Visible = False
                .Combo3.Visible = False
            Else
                .Combo2.Text = ""
                .Spinner1.Visible = True
                .Spinner1.Value = 12
                .Combo3.Visible = True
                .Combo2.Items.Clear()
                .Combo2.Items.Add("Every")
                .Combo2.Items.Add("As Necessary")
                .Combo2.Items.Add("Once")
                .Combo3.Items.Clear()
                .Combo3.Items.Add("Month")
                .Combo3.Items.Add("Months")
                .Combo3.Items.Add("Day")
                .Combo3.Items.Add("Days")
                .Combo3.Text = ""
            End If
        End With 'oNCPcomponentLib

    End Sub
    Private Sub signoff_cyclerefresh()

        With oNCPcomponentLib
            If .Combo2.Text = "Every" Then
                .Spinner1.Visible = True
                .Combo3.Visible = True
                If .Spinner1.Value = 0 Then
                    .Spinner1.Value = 12
                End If
                If .Combo3.Text = "Day" Or .Combo3.Text = "Days" Then
                    dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(27) = .Spinner1.Value
                    dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(26) = 0
                Else
                    dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(26) = .Spinner1.Value
                    dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(27) = 0
                End If
            ElseIf .Combo2.Text = "As Necessary" Then
                .Spinner1.Visible = False
                .Combo3.Visible = False
                dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(27) = -1
                dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(26) = -1
            ElseIf .Combo2.Text = "Once" Then
                .Spinner1.Visible = False
                .Combo3.Visible = False
                dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(27) = 0
                dsInterventions.Tables(0).Rows(.Gsel3.DataGrid.CurrentRowIndex)(26) = 0
            End If
        End With 'oNCPcomponentLib

    End Sub
    Private Sub StartConditionsTransaction()
        GetConditionsConnection()
        ConditionsTrans = ConditionsConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        ConditionsCmd.Transaction = ConditionsTrans
        ConditionsTransCommitted = False
    End Sub
    Private Sub LoadConditionsData()
        If ConditionsTransCommitted Then
            StartConditionsTransaction()
        End If
        Dim tq As String = "Select condition, condtype, condition_key from conditionslib where condtype='Condition' order by condition"
        '0. condition, 
        '1. condtype, 
        '2. condition_key 
        Try
            ConditionsCmd.CommandText = tq
            daConditions.SelectCommand = ConditionsCmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daConditions)
            daConditions.Fill(dsConditions, "Conditions")
            Try
                daConditions.InsertCommand = cb.GetInsertCommand()
            Catch ex2 As Exception
                MsgBox("Unable to create Insert Command - Conditions :" + ex2.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            Try
                daConditions.UpdateCommand = cb.GetUpdateCommand
            Catch ex2 As Exception
                MsgBox("Unable to create Update Command - Conditions :" + ex2.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            Try
                daConditions.DeleteCommand = cb.GetDeleteCommand
            Catch ex2 As Exception
                MsgBox("Unable to create Delete Command - Conditions :" + ex2.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try

        Catch ex As Exception
            MsgBox("Error: Unable to access Conditions table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Conditions")
        End Try
    End Sub
    Private Function GetConditionsConnection() As OdbcConnection
        Try
            ConditionsConnection.Open()
            ConditionsCmd = ConditionsConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Conditions Connection")
        End Try
        Return ConditionsConnection
    End Function
    Private Sub StartICD9Transaction()
        GetICD9Connection()
        ICD9Trans = ICD9Connection.BeginTransaction(IsolationLevel.ReadUncommitted)
        ICD9Cmd.Transaction = ICD9Trans
        ICD9TransCommitted = False
    End Sub
    Private Sub LoadICD9Data()
        Dim tq As String = "select title, code, type, medtype, icd9_key from icd9 order by title"
        If ICD9TransCommitted Then
            StartICD9Transaction()
        End If
        '0. title, 
        '1. code, 
        '2. type, 
        '3. medtype, 
        '4. icd9_key 
        Try
            ICD9Cmd.CommandText = tq
            daICD9.SelectCommand = ICD9Cmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daICD9)
            daICD9.Fill(dsICD9, "ICD9")
            Try
                daICD9.InsertCommand = cb.GetInsertCommand()
            Catch ex2 As Exception
                MsgBox("Unable to create Insert Command - ICD9 :" + ex2.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            Try
                daICD9.UpdateCommand = cb.GetUpdateCommand
            Catch ex2 As Exception
                MsgBox("Unable to create Update Command - ICD9 :" + ex2.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            Try
                daICD9.DeleteCommand = cb.GetDeleteCommand
            Catch ex2 As Exception
                MsgBox("Unable to create Delete Command - ICD9 :" + ex2.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try

        Catch ex As Exception
            MsgBox("Error: Unable to access ICD9 table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select ICD9")
        End Try


    End Sub
    Private Function GetICD9Connection() As OdbcConnection
        Try
            ICD9Connection.Open()
            ICD9Cmd = ICD9Connection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create ICD9 Connection")
        End Try
        Return ICD9Connection
    End Function
    Private Sub StartInterventionsTransaction()
        GetInterventionsConnection()
        InterventionsTrans = InterventionsConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        InterventionsCmd.Transaction = InterventionsTrans
        InterventionsTransCommitted = False
    End Sub
    Private Sub LoadInterventionData()
        If InterventionsTransCommitted Then
            StartInterventionsTransaction()
        End If
        Dim tq As String = "Select shortdesc, intervtype, linktype, so_instruct, so_notes, so_cyclemon, so_cycleday, so_title, so_resp_key, so_discipline, so_signoff, medication, dosage, route, frequency, psychotrop, antidepress, seffects, rx_notes, devicetype, "
        tq = tq + "domainn, namenumber, replaclife, mainttype, maintsched, how2get1, signoff_cyclemon, signoff_cycleday, trainobj_linkkey, intervention, nurseinterv_key from nurseintervlib order by shortdesc"
        ' 0. shortdesc, 
        ' 1. intervtype, 
        ' 2. linktype, 
        ' 3. so_instruct, 
        ' 4. so_notes, 
        ' 5. so_cyclemon, 
        ' 6. so_cycleday, 
        ' 7. so_title, 
        ' 8. so_resp_key, 
        ' 9. so_discipline, 
        '10. so_signoff, 
        '11. medication, 
        '12. dosage, 
        '13. route, 
        '14. frequency, 
        '15. psychotrop, 
        '16. antidepress, 
        '17. seffects, 
        '18. rx_notes, 
        '19. devicetype, 
        '20. domainn, 
        '21. namenumber, 
        '22. replaclife, 
        '23. mainttype, 
        '24. maintsched, 
        '25. how2get1, 
        '26. signoff_cyclemon, 
        '27. signoff_cycleday, 
        '28. trainobj_linkkey, 
        '29. intervention, 
        '30. nurseinterv_key 
        Try
            InterventionsCmd.CommandText = tq
            daInterventions.SelectCommand = InterventionsCmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daInterventions)
            daInterventions.Fill(dsInterventions, "Interventions")
            Try
                daInterventions.InsertCommand = cb.GetInsertCommand()
            Catch ex2 As Exception
                MsgBox("Unable to create Insert Command - Interventions :" + ex2.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            Try
                daInterventions.UpdateCommand = cb.GetUpdateCommand
            Catch ex2 As Exception
                MsgBox("Unable to create Update Command - Interventions :" + ex2.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            Try
                daInterventions.DeleteCommand = cb.GetDeleteCommand
            Catch ex2 As Exception
                MsgBox("Unable to create Delete Command - Interventions :" + ex2.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try

        Catch ex As Exception
            MsgBox("Error: Unable to access Interventions table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Interventions")
        End Try


    End Sub
    Private Function GetInterventionsConnection() As OdbcConnection
        Try
            InterventionsConnection.Open()
            InterventionsCmd = InterventionsConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create Interventions Connection")
        End Try
        Return InterventionsConnection
    End Function
    Private Sub StartPlanningItemsTransaction()
        GetPlanItemsConnection()
        PlanItemsTrans = PlanItemsConnection.BeginTransaction(IsolationLevel.ReadUncommitted)
        PlanItemsCmd.Transaction = PlanItemsTrans
        PlanItemsTransCommitted = False
    End Sub
    Private Sub LoadPlanningItemsData()
        If PlanItemsTransCommitted Then
            StartPlanningItemsTransaction()
        End If
        Dim tq As String = "Select need, goals, ncpp_key from ncpplanninglib order by need"
        '0. need, 
        '1. goals, 
        '2. ncpp_key 
        Try
            PlanItemsCmd.CommandText = tq
            daPlanItems.SelectCommand = PlanItemsCmd
            Dim cb As OdbcCommandBuilder = New OdbcCommandBuilder(daPlanItems)
            daPlanItems.Fill(dsPlanItems, "PlanItems")
            Try
                daPlanItems.InsertCommand = cb.GetInsertCommand()
            Catch ex2 As Exception
                MsgBox("Unable to create Insert Command - PlanItems :" + ex2.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            Try
                daPlanItems.UpdateCommand = cb.GetUpdateCommand
            Catch ex2 As Exception
                MsgBox("Unable to create Update Command - PlanItems :" + ex2.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            Try
                daPlanItems.DeleteCommand = cb.GetDeleteCommand
            Catch ex2 As Exception
                MsgBox("Unable to create Delete Command - PlanItems :" + ex2.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try

        Catch ex As Exception
            MsgBox("Error: Unable to access PlanItems table " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select PlanItems")
        End Try


    End Sub
    Private Function GetPlanItemsConnection() As OdbcConnection
        Try
            PlanItemsConnection.Open()
            PlanItemsCmd = PlanItemsConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create PlanItems Connection")
        End Try
        Return PlanItemsConnection
    End Function
    Private Sub PerformLogicBindings()
        With oNCPcomponentLib
            AddHandler .GSel3.DataGrid.CurrentCellChanged, AddressOf ActionOn_Gsel3_DataGrid_CurrentCellChanged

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

            AddHandler .Text1.GotFocus, AddressOf ActionOn_Text1_GotFocus
            AddHandler .Text2.GotFocus, AddressOf ActionOn_Text2_GotFocus
            AddHandler .Text3.GotFocus, AddressOf ActionOn_Text3_GotFocus
            AddHandler .seffects_Edit.GotFocus, AddressOf ActionOn_Seffects_Edit_GotFocus
            AddHandler .med_notes_Edit.GotFocus, AddressOf ActionOn_Med_notes_Edit_GotFocus
            AddHandler .NameNumber_Text.GotFocus, AddressOf ActionOn_NameNumber_Text_GotFocus
            AddHandler .DeviceType_Text.GotFocus, AddressOf ActionOn_DeviceType_Text_GotFocus
            AddHandler .ReplacLife_Text.GotFocus, AddressOf ActionOn_ReplacLife_Text_GotFocus
            AddHandler .MainType_Text.GotFocus, AddressOf ActionOn_MainType_Text_GotFocus
            AddHandler .MaintSched_Text.GotFocus, AddressOf ActionOn_MaintSched_Text_GotFocus
            AddHandler .how2get1_Edit.GotFocus, AddressOf ActionOn_How2get1_Edit_GotFocus
            AddHandler .Edit1.GotFocus, AddressOf ActionOn_Edit1_GotFocus
            AddHandler .Combo1.SelectedIndexChanged, AddressOf ActionOn_Combo1_SelectedIndexChanged
            AddHandler .Combo6.SelectedIndexChanged, AddressOf ActionOn_Combo6_SelectedIndexChanged
            AddHandler .Command1.Click, AddressOf ActionOn_Command1_Click
            AddHandler .Command2.Click, AddressOf ActionOn_Command2_Click
            AddHandler .btnApply.Click, AddressOf ActionOn_Apply_Click
            AddHandler .btnOK.Click, AddressOf ActionOn_Ok_Click
            AddHandler .btnCancel.Click, AddressOf ActionOn_Cancel_Click

            AddHandler .Combo1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Combo2.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Combo2.SelectedIndexChanged, AddressOf ActionSignoffCycle
            AddHandler .Combo4.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Combo4.SelectedIndexChanged, AddressOf ActionDoneCycle
            AddHandler .Spinner1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Spinner1.ValueChanged, AddressOf ActionSignoffCycle
            AddHandler .Spinner2.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Spinner2.ValueChanged, AddressOf ActionDoneCycle
            AddHandler .Combo5.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Combo5.SelectedIndexChanged, AddressOf ActionDoneCycle
            AddHandler .Combo3.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Combo3.SelectedIndexChanged, AddressOf ActionSignoffCycle
            AddHandler .Combo6.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Check1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Check2.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Command1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Command2.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Domain_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .dosage_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .med_freq_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .medicine_Combo.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .Pikfly1.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .psych_Check.GotFocus, AddressOf ActionDisableSpellChkr
            AddHandler .route_Combo.GotFocus, AddressOf ActionDisableSpellChkr

        End With 'oNCPcomponentLib
    End Sub
    Friend Sub ActionOn_Gsel3_DataGrid_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs)

        'If DataGrid3.Controls(2).Text.Trim <> dsInterventions.Tables(0).Rows(IIf(Me.Gsel3.DataGrid.CurrentRowIndex >= 0, Me.Gsel3.DataGrid.CurrentRowIndex, 0))(2) Then
        '    ShowInterventionsFields(DataGrid3.Controls(2).Text.Trim)
        'Else
        Dim z As Integer
        For z = 0 To allStaff.GetUpperBound(0)
            If allStaff(z).StaffKey = dsInterventions.Tables(0).Rows(oNCPcomponentLib.GSel2.DataGrid.CurrentRowIndex)(8) Then
                oNCPcomponentLib.Combo1.Text = allStaff(z).StaffName
                Exit For
            End If
        Next

        ShowInterventionsFields()

        ''If g3OK.Visible Then
        ''    InterventionsEnabler(True)
        ''Else
        ''    InterventionsEnabler(False)
        ''End If

        'End If
        'Dim ctrl As Control
        'Dim type As String
        'For Each ctrl In Me.Gsel1.DataGrid.Controls
        '    If ctrl.Name = "IntervType" Then
        '        type = ctrl.Text
        '        ShowInterventionsFields(type)
        '        'DirectCast(ctrl, ComboBox).SelectedIndex = z
        '        Exit For
        '    End If
        'Next

    End Sub 'ActionOnDataGrid3_CurrentCellChanged

    Friend Sub ActionOn_Gsel1_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oNCPcomponentLib
            InEdit = False
            .GSel1.DataGrid.ReadOnly = False
            .GSel1.DataGrid.AllowNavigation = True
            .GSel1.DataGrid.Enabled = True
            Try
                .BindingContext(dsConditions.Tables("Conditions")).EndCurrentEdit()
                .BindingContext(dsConditions.Tables("Conditions")).Position = .BindingContext(dsConditions.Tables("Conditions")).Count - 1
                .BindingContext(dsConditions.Tables("Conditions")).AddNew()
                .BindingContext(dsConditions.Tables("Conditions")).Position = .BindingContext(dsConditions.Tables("Conditions")).Count - 1
                Dim NewRowDex As Integer = .BindingContext(dsConditions.Tables("Conditions")).Position
                '0. condition, 
                '1. condtype, 
                '2. condition_key 
                dsConditions.Tables(0).Rows(NewRowDex)(0) = ""
                dsConditions.Tables(0).Rows(NewRowDex)(1) = "Condition"
                dsConditions.Tables(0).Rows(NewRowDex)(2) = -1

                .GSel1.DataGrid.CurrentRowIndex = .BindingContext(dsConditions.Tables("Conditions")).Count - 1
                .GSel1.DataGrid.Refresh()
                .Refresh()
                dsConditions.Tables("Conditions").Rows(.GSel1.DataGrid.CurrentRowIndex)(2) = GetaKey("conditionslib")
            Catch ex As Exception
                MsgBox("Error encountered trying to add a new row to the Conditions dataset - " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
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
        End With 'oNCPcomponentLib

    End Sub 'ActionOn_g1Insert_Click

    Friend Sub ActionOn_Gsel1_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oNCPcomponentLib
            dsConditions.Tables("Conditions").Rows(.GSel1.DataGrid.CurrentRowIndex).BeginEdit()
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
        End With 'oNCPcomponentLib

    End Sub 'ActionOn_g1Edit_Click

    Friend Sub ActionOn_Gsel1_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oNCPcomponentLib
            .BindingContext(dsConditions.Tables("Conditions")).RemoveAt(.GSel1.DataGrid.CurrentRowIndex)
            dsConditions.Tables("Conditions").Rows(.GSel1.DataGrid.CurrentRowIndex).EndEdit()
            daConditions.Update(dsConditions.Tables("Conditions"))
        End With 'oNCPcomponentLib

    End Sub 'ActionOn_g1Delete_Click

    Friend Sub ActionOn_Gsel1_Ok_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oNCPcomponentLib
            If "" <> dsConditions.Tables("Conditions").Rows(.GSel1.DataGrid.CurrentRowIndex)(0).trim Then
                dsConditions.Tables("Conditions").Rows(.GSel1.DataGrid.CurrentRowIndex).EndEdit()
                Try
                    daConditions.Update(dsConditions.Tables("Conditions"))
                Catch ex As Exception
                    MsgBox("Unable to save changes - " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                End Try
                InEdit = False
                .GSel1.gDelete.Enabled = CanDeleteConditions
                .GSel1.gInsert.Enabled = CanInsertConditions
                .GSel1.gEdit.Enabled = CanEditConditions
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
        End With 'oNCPcomponentLib

    End Sub 'ActionOn_g1Ok_Click

    Friend Sub ActionOn_Gsel1_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oNCPcomponentLib
            .BindingContext(dsConditions.Tables("Conditions")).CancelCurrentEdit()
            If InEdit Then
                dsConditions.Tables("Conditions").Rows(.GSel1.DataGrid.CurrentRowIndex).CancelEdit()
                dsConditions.Tables("Conditions").Rows(.GSel1.DataGrid.CurrentRowIndex).RejectChanges()
            Else
                .BindingContext(dsConditions.Tables("Conditions")).RemoveAt(.GSel1.DataGrid.CurrentRowIndex)
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel1.DataGrid.DataSource, .GSel1.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel1.DataGrid.Refresh()
            InEdit = False
            .GSel1.gDelete.Enabled = CanDeleteConditions
            .GSel1.gInsert.Enabled = CanInsertConditions
            .GSel1.gEdit.Enabled = CanEditConditions
            .GSel1.gDelete.Visible = True
            .GSel1.gEdit.Visible = True
            .GSel1.gInsert.Visible = True
            .GSel1.gOK.Visible = False
            .GSel1.gCancel.Visible = False
        End With 'oNCPcomponentLib

    End Sub 'ActionOn_g1Cancel_Click

    Friend Sub ActionOn_Gsel2_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oNCPcomponentLib
            InEdit = False
            .GSel2.DataGrid.ReadOnly = False
            .GSel2.DataGrid.AllowNavigation = True
            .GSel2.DataGrid.Enabled = True
            Try
                .BindingContext(dsICD9.Tables("ICD9")).EndCurrentEdit()
                .BindingContext(dsICD9.Tables("ICD9")).Position = .BindingContext(dsICD9.Tables("ICD9")).Count - 1
                .BindingContext(dsICD9.Tables("ICD9")).AddNew()
                .BindingContext(dsICD9.Tables("ICD9")).Position = .BindingContext(dsICD9.Tables("ICD9")).Count - 1
                Dim NewRowDex As Integer = .BindingContext(dsICD9.Tables("ICD9")).Position
                '0. title, 
                '1. code, 
                '2. type, 
                '3. medtype, 
                '4. icd9_key 
                dsICD9.Tables(0).Rows(NewRowDex)(0) = ""
                dsICD9.Tables(0).Rows(NewRowDex)(1) = ""
                dsICD9.Tables(0).Rows(NewRowDex)(2) = ""
                dsICD9.Tables(0).Rows(NewRowDex)(3) = ""
                dsICD9.Tables(0).Rows(NewRowDex)(4) = -1

                .GSel2.DataGrid.CurrentRowIndex = .BindingContext(dsICD9.Tables("ICD9")).Count - 1
                .GSel2.DataGrid.Refresh()
                .Refresh()
                dsICD9.Tables("ICD9").Rows(.GSel2.DataGrid.CurrentRowIndex)(4) = GetaKey("ICD9")
            Catch ex As Exception
                MsgBox("Error encountered trying to add a new row to the ICD9 dataset - " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            .GSel2.DataGrid.ReadOnly = False
            .GSel2.DataGrid.AllowNavigation = False
            .GSel2.DataGrid.Enabled = True
            .GSel2.gDelete.Enabled = False
            .GSel2.gDelete.Visible = False
            .GSel2.gEdit.Visible = False
            .GSel2.gInsert.Visible = False
            .GSel2.gOK.Visible = True
            .GSel2.gCancel.Visible = True
        End With 'oNCPcomponentLib

    End Sub 'ActionOn_g2Insert_Click

    Friend Sub ActionOn_Gsel2_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oNCPcomponentLib
            dsICD9.Tables("ICD9").Rows(.GSel2.DataGrid.CurrentRowIndex).BeginEdit()
            .GSel2.DataGrid.ReadOnly = False
            .GSel2.DataGrid.AllowNavigation = False
            .GSel2.DataGrid.Enabled = True
            InEdit = True
            .GSel2.gDelete.Enabled = False
            .GSel2.gDelete.Visible = False
            .GSel2.gEdit.Visible = False
            .GSel2.gInsert.Visible = False
            .GSel2.gOK.Visible = True
            .GSel2.gCancel.Visible = True
        End With 'oNCPcomponentLib

    End Sub 'ActionOn_g2Edit_Click

    Friend Sub ActionOn_Gsel2_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oNCPcomponentLib
            .BindingContext(dsICD9.Tables("ICD9")).RemoveAt(.GSel2.DataGrid.CurrentRowIndex)
            dsICD9.Tables("ICD9").Rows(.GSel2.DataGrid.CurrentRowIndex).EndEdit()
            daICD9.Update(dsICD9.Tables("ICD9"))
        End With 'oNCPcomponentLib

    End Sub 'ActionOn_g2Delete_Click

    Friend Sub ActionOn_Gsel2_OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oNCPcomponentLib
            If "" <> dsICD9.Tables("ICD9").Rows(.GSel2.DataGrid.CurrentRowIndex)(0).trim Then
                dsICD9.Tables("ICD9").Rows(.GSel2.DataGrid.CurrentRowIndex).EndEdit()
                Try
                    daICD9.Update(dsICD9.Tables("ICD9"))
                Catch ex As Exception
                    MsgBox("Unable to save changes - " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                End Try
                InEdit = False
                .GSel2.gDelete.Enabled = CanDeleteICD9
                .GSel2.gInsert.Enabled = CanInsertICD9
                .GSel2.gEdit.Enabled = CanEditICD9
                .GSel2.gDelete.Visible = True
                .GSel2.gEdit.Visible = True
                .GSel2.gInsert.Visible = True
                .GSel2.gOK.Visible = False
                .GSel2.gCancel.Visible = False
            Else
                Dim usersaid As MsgBoxResult
                usersaid = MsgBox("You must enter a Disease.  Click OK to try again.  Click Cancel to abandon.", MsgBoxStyle.Exclamation + MsgBoxStyle.OkCancel)
                If usersaid = vbCancel Then
                    ActionOn_Gsel2_Cancel_Click(sender, e)
                End If
            End If
        End With 'oNCPcomponentLib

    End Sub 'ActionOn_g2OK_Click

    Friend Sub ActionOn_Gsel2_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oNCPcomponentLib
            .BindingContext(dsICD9.Tables("ICD9")).CancelCurrentEdit()
            If InEdit Then
                dsICD9.Tables("ICD9").Rows(.GSel2.DataGrid.CurrentRowIndex).CancelEdit()
                dsICD9.Tables("ICD9").Rows(.GSel2.DataGrid.CurrentRowIndex).RejectChanges()
            Else
                .BindingContext(dsICD9.Tables("ICD9")).RemoveAt(.GSel2.DataGrid.CurrentRowIndex)
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel2.DataGrid.DataSource, .GSel2.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel2.DataGrid.Refresh()
            InEdit = False
            .GSel2.gDelete.Enabled = CanDeleteICD9
            .GSel2.gInsert.Enabled = CanInsertICD9
            .GSel2.gEdit.Enabled = CanEditICD9
            .GSel2.gDelete.Visible = True
            .GSel2.gEdit.Visible = True
            .GSel2.gInsert.Visible = True
            .GSel2.gOK.Visible = False
            .GSel2.gCancel.Visible = False
        End With 'oNCPcomponentLib

    End Sub 'ActionOn_g2Cancel_Click

    Friend Sub ActionOn_Gsel3_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oNCPcomponentLib
            InEdit = False
            .GSel3.DataGrid.ReadOnly = False
            .GSel3.DataGrid.AllowNavigation = True
            .GSel3.DataGrid.Enabled = True
            Try
                .BindingContext(dsInterventions.Tables("Interventions")).EndCurrentEdit()
                .BindingContext(dsInterventions.Tables("Interventions")).Position = .BindingContext(dsInterventions.Tables("Interventions")).Count - 1
                .BindingContext(dsInterventions.Tables("Interventions")).AddNew()
                .BindingContext(dsInterventions.Tables("Interventions")).Position = .BindingContext(dsInterventions.Tables("Interventions")).Count - 1
                Dim NewRowDex As Integer = .BindingContext(dsInterventions.Tables("Interventions")).Position
                dsInterventions.Tables(0).Rows(NewRowDex)(0) = "" ' 0. shortdesc, 
                dsInterventions.Tables(0).Rows(NewRowDex)(1) = "" ' 1. intervtype, 
                dsInterventions.Tables(0).Rows(NewRowDex)(2) = "" ' 2. linktype, 
                dsInterventions.Tables(0).Rows(NewRowDex)(3) = "" ' 3. so_instruct, 
                dsInterventions.Tables(0).Rows(NewRowDex)(4) = "" ' 4. so_notes, 
                dsInterventions.Tables(0).Rows(NewRowDex)(5) = 0 ' 5. so_cyclemon, 
                dsInterventions.Tables(0).Rows(NewRowDex)(6) = 0 ' 6. so_cycleday, 
                dsInterventions.Tables(0).Rows(NewRowDex)(7) = "" ' 7. so_title, 
                dsInterventions.Tables(0).Rows(NewRowDex)(8) = "" ' 8. so_resp_key, 
                dsInterventions.Tables(0).Rows(NewRowDex)(9) = "" ' 9. so_discipline, 
                dsInterventions.Tables(0).Rows(NewRowDex)(10) = 0 '10. so_signoff, 
                dsInterventions.Tables(0).Rows(NewRowDex)(11) = "" '11. medication, 
                dsInterventions.Tables(0).Rows(NewRowDex)(12) = "" '12. dosage, 
                dsInterventions.Tables(0).Rows(NewRowDex)(13) = "" '13. route, 
                dsInterventions.Tables(0).Rows(NewRowDex)(14) = "" '14. frequency, 
                dsInterventions.Tables(0).Rows(NewRowDex)(15) = False '15. psychotrop, 
                dsInterventions.Tables(0).Rows(NewRowDex)(16) = False '16. antidepress, 
                dsInterventions.Tables(0).Rows(NewRowDex)(17) = "" '17. seffects, 
                dsInterventions.Tables(0).Rows(NewRowDex)(18) = "" '18. rx_notes, 
                dsInterventions.Tables(0).Rows(NewRowDex)(19) = "" '19. devicetype, 
                dsInterventions.Tables(0).Rows(NewRowDex)(20) = "" '20. domainn, 
                dsInterventions.Tables(0).Rows(NewRowDex)(21) = "" '21. namenumber, 
                dsInterventions.Tables(0).Rows(NewRowDex)(22) = "" '22. replaclife, 
                dsInterventions.Tables(0).Rows(NewRowDex)(23) = "" '23. mainttype, 
                dsInterventions.Tables(0).Rows(NewRowDex)(24) = "" '24. maintsched, 
                dsInterventions.Tables(0).Rows(NewRowDex)(25) = "" '25. how2get1, 
                dsInterventions.Tables(0).Rows(NewRowDex)(26) = False '26. signoff_cyclemon, 
                dsInterventions.Tables(0).Rows(NewRowDex)(27) = 0 '27. signoff_cycleday, 
                dsInterventions.Tables(0).Rows(NewRowDex)(28) = 0 '28. trainobj_linkkey, 
                dsInterventions.Tables(0).Rows(NewRowDex)(28) = "" '29. intervention, 
                dsInterventions.Tables(0).Rows(NewRowDex)(30) = -1 '30. nurseinterv_key 

                .GSel3.DataGrid.CurrentRowIndex = .BindingContext(dsInterventions.Tables("Interventions")).Count - 1
                .GSel3.DataGrid.Refresh()
                .Refresh()
                dsInterventions.Tables("Interventions").Rows(.GSel3.DataGrid.CurrentRowIndex)(30) = GetaKey("nurseintervlib")
            Catch ex As Exception
                MsgBox("Error encountered trying to add a new row to the Interventions dataset - " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            InterventionsEnabler(True)
            .GSel3.DataGrid.ReadOnly = False
            .GSel3.DataGrid.AllowNavigation = False
            .GSel3.DataGrid.Enabled = True
            .GSel3.gDelete.Enabled = False
            .GSel3.gDelete.Visible = False
            .GSel3.gEdit.Visible = False
            .GSel3.gInsert.Visible = False
            .GSel3.gOK.Visible = True
            .GSel3.gCancel.Visible = True
        End With 'oNCPcomponentLib

    End Sub 'ActionOn_g3Insert_Click

    Friend Sub ActionOn_Gsel3_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        InterventionsEnabler(True)

        With oNCPcomponentLib
            dsInterventions.Tables("Interventions").Rows(.GSel3.DataGrid.CurrentRowIndex).BeginEdit()
            .GSel3.DataGrid.ReadOnly = False
            .GSel3.DataGrid.AllowNavigation = False
            .GSel3.DataGrid.Enabled = True
            InEdit = True
            .GSel3.gDelete.Enabled = False
            .GSel3.gDelete.Visible = False
            .GSel3.gEdit.Visible = False
            .GSel3.gInsert.Visible = False
            .GSel3.gOK.Visible = True
            .GSel3.gCancel.Visible = True
        End With 'oNCPcomponentLib

    End Sub 'ActionOn_g3Edit_Click

    Friend Sub ActionOn_Gsel3_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oNCPcomponentLib
            .BindingContext(dsInterventions.Tables("Interventions")).RemoveAt(.GSel3.DataGrid.CurrentRowIndex)
            dsInterventions.Tables("Interventions").Rows(.GSel3.DataGrid.CurrentRowIndex).EndEdit()
            daInterventions.Update(dsInterventions.Tables("Interventions"))
        End With 'oNCPcomponentLib

    End Sub 'ActionOn_g3Delete_Click

    Friend Sub ActionOn_Gsel3_OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        InterventionsEnabler(False)

        With oNCPcomponentLib
            If "" <> dsInterventions.Tables("Interventions").Rows(.GSel3.DataGrid.CurrentRowIndex)(0).trim Then
                dsInterventions.Tables("Interventions").Rows(.GSel3.DataGrid.CurrentRowIndex).EndEdit()
                Try
                    daInterventions.Update(dsInterventions.Tables("Interventions"))
                Catch ex As Exception
                    MsgBox("Unable to save changes - " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                End Try

                InEdit = False
                .GSel3.gDelete.Enabled = CanDeleteInterventions
                .GSel3.gInsert.Enabled = CanInsertInterventions
                .GSel3.gEdit.Enabled = CanEditInterventions
                .GSel3.gDelete.Visible = True
                .GSel3.gEdit.Visible = True
                .GSel3.gInsert.Visible = True
                .GSel3.gOK.Visible = False
                .GSel3.gCancel.Visible = False
            Else
                Dim usersaid As MsgBoxResult
                usersaid = MsgBox("You must enter an Intervention.  Click OK to try again.  Click Cancel to abandon.", MsgBoxStyle.Exclamation + MsgBoxStyle.OkCancel)
                If usersaid = vbCancel Then
                    ActionOn_Gsel3_Cancel_Click(sender, e)
                End If
            End If
        End With 'oNCPcomponentLib

    End Sub 'ActionOn_g3OK_Click

    Friend Sub ActionOn_Gsel3_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oNCPcomponentLib
            .BindingContext(dsInterventions.Tables("Interventions")).CancelCurrentEdit()
            If InEdit Then
                dsInterventions.Tables("Interventions").Rows(.GSel3.DataGrid.CurrentRowIndex).CancelEdit()
                dsInterventions.Tables("Interventions").Rows(.GSel3.DataGrid.CurrentRowIndex).RejectChanges()
            Else
                .BindingContext(dsInterventions.Tables("Interventions")).RemoveAt(.GSel3.DataGrid.CurrentRowIndex)
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel3.DataGrid.DataSource, .GSel3.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel3.DataGrid.Refresh()
            InEdit = False
            .GSel3.gDelete.Enabled = CanDeleteInterventions
            .GSel3.gInsert.Enabled = CanInsertInterventions
            .GSel3.gEdit.Enabled = CanEditInterventions
            .GSel3.gDelete.Visible = True
            .GSel3.gEdit.Visible = True
            .GSel3.gInsert.Visible = True
            .GSel3.gOK.Visible = False
            .GSel3.gCancel.Visible = False
        End With 'oNCPcomponentLib

        InterventionsEnabler(False)

    End Sub 'ActionOn_g3Cancel_Click

    Friend Sub ActionOn_Gsel4_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oNCPcomponentLib
            InEdit = False
            .GSel4.DataGrid.ReadOnly = False
            .GSel4.DataGrid.AllowNavigation = True
            .GSel4.DataGrid.Enabled = True
            Try
                .BindingContext(dsPlanItems.Tables("PlanItems")).EndCurrentEdit()
                .BindingContext(dsPlanItems.Tables("PlanItems")).Position = .BindingContext(dsPlanItems.Tables("PlanItems")).Count - 1
                .BindingContext(dsPlanItems.Tables("PlanItems")).AddNew()
                .BindingContext(dsPlanItems.Tables("PlanItems")).Position = .BindingContext(dsPlanItems.Tables("PlanItems")).Count - 1
                Dim NewRowDex As Integer = .BindingContext(dsPlanItems.Tables("PlanItems")).Position
                '0. need, 
                '1. goals, 
                '2. ncpp_key 
                dsPlanItems.Tables(0).Rows(NewRowDex)(0) = ""
                dsPlanItems.Tables(0).Rows(NewRowDex)(1) = ""
                dsPlanItems.Tables(0).Rows(NewRowDex)(2) = -1

                .GSel4.DataGrid.CurrentRowIndex = .BindingContext(dsPlanItems.Tables("PlanItems")).Count - 1
                .GSel4.DataGrid.Refresh()
                .Refresh()
                dsPlanItems.Tables("PlanItems").Rows(.GSel4.DataGrid.CurrentRowIndex)(2) = GetaKey("ncpplanninglib")
            Catch ex As Exception
                MsgBox("Error encountered trying to add a new row to the PlanItems dataset - " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
            End Try
            .GSel4.DataGrid.ReadOnly = False
            .GSel4.DataGrid.AllowNavigation = False
            .GSel4.DataGrid.Enabled = True
            .GSel4.gDelete.Enabled = False
            .GSel4.gDelete.Visible = False
            .GSel4.gEdit.Visible = False
            .GSel4.gInsert.Visible = False
            .GSel4.gOK.Visible = True
            .GSel4.gCancel.Visible = True
        End With 'oNCPcomponentLib

    End Sub 'ActionOn_g4Insert_Click

    Friend Sub ActionOn_Gsel4_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oNCPcomponentLib
            dsPlanItems.Tables("PlanItems").Rows(.GSel4.DataGrid.CurrentRowIndex).BeginEdit()
            .GSel4.DataGrid.ReadOnly = False
            .GSel4.DataGrid.AllowNavigation = False
            .GSel4.DataGrid.Enabled = True
            InEdit = True
            .GSel4.gDelete.Enabled = False
            .GSel4.gDelete.Visible = False
            .GSel4.gEdit.Visible = False
            .GSel4.gInsert.Visible = False
            .GSel4.gOK.Visible = True
            .GSel4.gCancel.Visible = True
        End With 'oNCPcomponentLib

    End Sub 'ActionOn_g4Edit_Click

    Friend Sub ActionOn_Gsel4_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oNCPcomponentLib
            .BindingContext(dsPlanItems.Tables("PlanItems")).RemoveAt(.GSel4.DataGrid.CurrentRowIndex)
            dsPlanItems.Tables("PlanItems").Rows(.GSel4.DataGrid.CurrentRowIndex).EndEdit()
            daPlanItems.Update(dsPlanItems.Tables("PlanItems"))
        End With 'oNCPcomponentLib

    End Sub 'ActionOn_g4Delete_Click

    Friend Sub ActionOn_Gsel4_OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oNCPcomponentLib
            If "" <> dsPlanItems.Tables("PlanItems").Rows(.GSel4.DataGrid.CurrentRowIndex)(0).trim Then
                dsPlanItems.Tables("PlanItems").Rows(.GSel4.DataGrid.CurrentRowIndex).EndEdit()
                Try
                    daPlanItems.Update(dsPlanItems.Tables("PlanItems"))
                Catch ex As Exception
                    MsgBox("Unable to save changes - " + ex.Message, MsgBoxStyle.Exclamation + MsgBoxStyle.OkOnly)
                End Try
                InEdit = False
                .GSel4.gDelete.Enabled = CanDeletePlanItems
                .GSel4.gInsert.Enabled = CanInsertPlanItems
                .GSel4.gEdit.Enabled = CanEditPlanItems
                .GSel4.gDelete.Visible = True
                .GSel4.gEdit.Visible = True
                .GSel4.gInsert.Visible = True
                .GSel4.gOK.Visible = False
                .GSel4.gCancel.Visible = False
            Else
                Dim usersaid As MsgBoxResult
                usersaid = MsgBox("You must enter a Planning Item.  Click OK to try again.  Click Cancel to abandon.", MsgBoxStyle.Exclamation + MsgBoxStyle.OkCancel)
                If usersaid = vbCancel Then
                    ActionOn_Gsel4_Cancel_Click(sender, e)
                End If
            End If
        End With 'oNCPcomponentLib

    End Sub 'ActionOn_g4OK_Click

    Friend Sub ActionOn_Gsel4_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oNCPcomponentLib
            .BindingContext(dsPlanItems.Tables("PlanItems")).CancelCurrentEdit()
            If InEdit Then
                dsPlanItems.Tables("PlanItems").Rows(.GSel4.DataGrid.CurrentRowIndex).CancelEdit()
                dsPlanItems.Tables("PlanItems").Rows(.GSel4.DataGrid.CurrentRowIndex).RejectChanges()
            Else
                .BindingContext(dsPlanItems.Tables("PlanItems")).RemoveAt(.GSel4.DataGrid.CurrentRowIndex)
            End If
            Dim cm As CurrencyManager = DirectCast(.BindingContext(.GSel4.DataGrid.DataSource, .GSel4.DataGrid.DataMember), CurrencyManager)
            cm.Refresh()
            .GSel4.DataGrid.Refresh()
            InEdit = False
            .GSel4.gDelete.Enabled = CanDeletePlanItems
            .GSel4.gInsert.Enabled = CanInsertPlanItems
            .GSel4.gEdit.Enabled = CanEditPlanItems
            .GSel4.gDelete.Visible = True
            .GSel4.gEdit.Visible = True
            .GSel4.gInsert.Visible = True
            .GSel4.gOK.Visible = False
            .GSel4.gCancel.Visible = False
        End With 'oNCPcomponentLib

    End Sub 'ActionOn_g4Cancel_Click

    Private Sub LoadRays()
        GetGetRaysConnection()
        Dim tq As String = "EXEC trainobjlist"
        '0. progdesc, 
        '1. program_key, 
        Try
            GetRaysCmd.CommandText = tq
            daGetRays.SelectCommand = GetRaysCmd
            daGetRays.Fill(dsGetRays, "trainobjlist")
            If dsGetRays.Tables("trainobjlist").Rows.Count > 0 Then
                Dim TableRow As DataRow
                ReDim trainobjray(dsGetRays.Tables("trainobjlist").Rows.Count - 1, 1)
                Dim I As Integer = 0
                For Each TableRow In dsGetRays.Tables("trainobjlist").Rows
                    trainobjray(I, 0) = TableRow("progdesc").trim
                    trainobjray(I, 1) = TableRow("program_key")
                    I = I + 1
                Next
                TrainObjTable.Columns.Add("progdesc")
                TrainObjTable.Columns.Add("program_key")
                For I = 0 To trainobjray.GetUpperBound(0)
                    TrainObjTable.Rows.Add(New Object() {trainobjray(I, 0), trainobjray(I, 1)})
                Next
            End If
        Catch ex As Exception
            MsgBox("Error: Unable to execute stored porcedure trainobjlist " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Execute Stored Procedure")
        End Try
        Try
            tq = "select item from piklist where fieldd='MEDS.DOSAGE'"
            GetRaysCmd.CommandText = tq
            daGetRays.SelectCommand = GetRaysCmd
            daGetRays.Fill(dsGetRays, "dosage")
            If dsGetRays.Tables("dosage").Rows.Count > 0 Then
                Dim TableRow As DataRow
                ReDim DosageRay(dsGetRays.Tables("dosage").Rows.Count - 1)
                Dim I As Integer = 0
                For Each TableRow In dsGetRays.Tables("dosage").Rows
                    DosageRay(I) = TableRow("item").trim
                    I = I + 1
                Next
                For I = 0 To DosageRay.GetUpperBound(0)
                    oNCPcomponentLib.dosage_Combo.Items.Add(DosageRay(I))
                Next
            End If
        Catch ex As Exception
            MsgBox("Error: Unable to select form Piklist there fieldd = MEDS.DOSAGE: " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Piklist")
        End Try

        Try
            tq = "select item from piklist where fieldd='MEDS.MEDICINE'"
            GetRaysCmd.CommandText = tq
            daGetRays.SelectCommand = GetRaysCmd
            daGetRays.Fill(dsGetRays, "medicine")
            If dsGetRays.Tables("medicine").Rows.Count > 0 Then
                Dim TableRow As DataRow
                ReDim MedsRay(dsGetRays.Tables("medicine").Rows.Count - 1)
                Dim I As Integer = 0
                For Each TableRow In dsGetRays.Tables("medicine").Rows
                    MedsRay(I) = TableRow("item").trim
                    I = I + 1
                Next
                For I = 0 To MedsRay.GetUpperBound(0)
                    oNCPcomponentLib.medicine_Combo.Items.Add(MedsRay(I))
                Next
            End If
        Catch ex As Exception
            MsgBox("Error: Unable to select form Piklist there fieldd = MEDS.MEDICINE: " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Piklist")
        End Try

        Dim z As Integer
        For z = 0 To alldomans.GetUpperBound(0)
            oNCPcomponentLib.Domain_Combo.Items.Add(alldomans(z))
        Next

        Try
            tq = "select item from piklist where fieldd='MEDS.ROUTE'"
            GetRaysCmd.CommandText = tq
            daGetRays.SelectCommand = GetRaysCmd
            daGetRays.Fill(dsGetRays, "route")
            If dsGetRays.Tables("route").Rows.Count > 0 Then
                Dim TableRow As DataRow
                ReDim RouteRay(dsGetRays.Tables("route").Rows.Count - 1)
                Dim I As Integer = 0
                For Each TableRow In dsGetRays.Tables("route").Rows
                    RouteRay(I) = TableRow("item").trim
                    I = I + 1
                Next
                For I = 0 To RouteRay.GetUpperBound(0)
                    oNCPcomponentLib.route_Combo.Items.Add(RouteRay(I))
                Next
            End If
        Catch ex As Exception
            MsgBox("Error: Unable to select form Piklist there fieldd = MEDS.ROUTE: " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Piklist")
        End Try

        Try
            tq = "select item from piklist where fieldd='MEDS.FREQ'"
            GetRaysCmd.CommandText = tq
            daGetRays.SelectCommand = GetRaysCmd
            daGetRays.Fill(dsGetRays, "freq")
            If dsGetRays.Tables("freq").Rows.Count > 0 Then
                Dim TableRow As DataRow
                ReDim FreqRay(dsGetRays.Tables("freq").Rows.Count - 1)
                Dim I As Integer = 0
                For Each TableRow In dsGetRays.Tables("freq").Rows
                    FreqRay(I) = TableRow("item").trim
                    I = I + 1
                Next
                For I = 0 To FreqRay.GetUpperBound(0)
                    oNCPcomponentLib.med_freq_Combo.Items.Add(FreqRay(I))
                Next
            End If
        Catch ex As Exception
            MsgBox("Error: Unable to select form Piklist there fieldd = MEDS.FREQ: " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Piklist")
        End Try

        AllStaffTable.Columns.Add("StaffName")
        AllStaffTable.Columns.Add("StaffKey")
        For z = 0 To allStaff.GetUpperBound(0)
            AllStaffTable.Rows.Add(New Object() {allStaff(z).StaffName, allStaff(z).StaffKey})
        Next

        With oNCPcomponentLib
            .Combo1.DataSource = AllStaffTable
            .Combo1.DisplayMember = "StaffName"
            .Combo1.ValueMember = "StaffKey"

            Try
                tq = "select item from piklist where fieldd='DISCIPLINE '"
                GetRaysCmd.CommandText = tq
                daGetRays.SelectCommand = GetRaysCmd
                daGetRays.Fill(dsGetRays, "discipline")
                If dsGetRays.Tables("discipline").Rows.Count > 0 Then
                    Dim TableRow As DataRow
                    ReDim DisciplineRay(dsGetRays.Tables("discipline").Rows.Count - 1)
                    Dim I As Integer = 0
                    For Each TableRow In dsGetRays.Tables("discipline").Rows
                        DisciplineRay(I) = TableRow("item").trim
                        I = I + 1
                    Next
                    For I = 0 To DisciplineRay.GetUpperBound(0)
                        .Pikfly1.Items.Add(DisciplineRay(I))
                    Next
                End If
            Catch ex As Exception
                MsgBox("Error: Unable to select form Piklist there fieldd = DISCIPLINE : " & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Select Piklist")
            End Try

            .Combo2.Items.Add("Every")
            .Combo2.Items.Add("As Necessary")
            .Combo2.Items.Add("Once")

            .Combo4.Items.Add("Every")
            .Combo4.Items.Add("As Necessary")
            .Combo4.Items.Add("Once")

            .Combo3.Items.Add("Month")
            .Combo3.Items.Add("Months")
            .Combo3.Items.Add("Day")
            .Combo3.Items.Add("Days")

            .Combo5.Items.Add("Month")
            .Combo5.Items.Add("Months")
            .Combo5.Items.Add("Day")
            .Combo5.Items.Add("Days")
        End With 'oNCPcomponentLib

    End Sub
    Private Function GetGetRaysConnection() As OdbcConnection
        Try
            GetRaysConnection.Open()
            GetRaysCmd = GetRaysConnection.CreateCommand
        Catch ex As Exception
            MsgBox("Error:  Unable to open connection" & ex.Message & ": " & ex.Source, MsgBoxStyle.OkOnly, "Create GetRays Connection")
        End Try
        Return GetRaysConnection
    End Function

    Friend Sub ActionOn_Text3_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oNCPcomponentLib
            TextToCheck = .Text3.Text
            ControlBeingChecked = .Text3
            .btnSpellChkr.Enabled = True
        End With 'oNCPcomponentLib

    End Sub 'ActionOnText3_GotFocus

    Friend Sub ActionOn_Text1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oNCPcomponentLib
            TextToCheck = .Text1.Text
            ControlBeingChecked = .Text1
            .btnSpellChkr.Enabled = True
        End With 'oNCPcomponentLib

    End Sub 'ActionOnText1_GotFocus

    Friend Sub ActionOn_Text2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oNCPcomponentLib
            TextToCheck = .Text2.Text
            ControlBeingChecked = .Text2
            .btnSpellChkr.Enabled = True
        End With 'oNCPcomponentLib

    End Sub 'ActionOnText2_GotFocus

    Friend Sub ActionOn_Seffects_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oNCPcomponentLib
            TextToCheck = .seffects_Edit.Text
            ControlBeingChecked = .seffects_Edit
            .btnSpellChkr.Enabled = True
        End With 'oNCPcomponentLib

    End Sub 'ActionOnSeffects_Edit_GotFocus

    Friend Sub ActionOn_Med_notes_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oNCPcomponentLib
            TextToCheck = .med_notes_Edit.Text
            ControlBeingChecked = .med_notes_Edit
            .btnSpellChkr.Enabled = True
        End With 'oNCPcomponentLib

    End Sub 'ActionOnMed_notes_Edit_GotFocus

    Friend Sub ActionOn_NameNumber_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oNCPcomponentLib
            TextToCheck = .NameNumber_Text.Text
            ControlBeingChecked = .NameNumber_Text
            .btnSpellChkr.Enabled = True
        End With 'oNCPcomponentLib

    End Sub 'ActionOnNameNumber_Text_GotFocus

    Friend Sub ActionOn_DeviceType_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oNCPcomponentLib
            TextToCheck = .DeviceType_Text.Text
            ControlBeingChecked = .DeviceType_Text
            .btnSpellChkr.Enabled = True
        End With 'oNCPcomponentLib

    End Sub 'ActionOnDeviceType_Text_GotFocus

    Friend Sub ActionOn_ReplacLife_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oNCPcomponentLib
            TextToCheck = .ReplacLife_Text.Text
            ControlBeingChecked = .ReplacLife_Text
            .btnSpellChkr.Enabled = True
        End With 'oNCPcomponentLib

    End Sub 'ActionOnReplacLife_Text_GotFocus

    Friend Sub ActionOn_MainType_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oNCPcomponentLib
            TextToCheck = .MainType_Text.Text
            ControlBeingChecked = .MainType_Text
            .btnSpellChkr.Enabled = True
        End With 'oNCPcomponentLib

    End Sub 'ActionOnMainType_Text_GotFocus

    Friend Sub ActionOn_MaintSched_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oNCPcomponentLib
            TextToCheck = .MaintSched_Text.Text
            ControlBeingChecked = .MaintSched_Text
            .btnSpellChkr.Enabled = True
        End With 'oNCPcomponentLib

    End Sub 'ActionOnMaintSched_Text_GotFocus

    Friend Sub ActionOn_How2get1_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oNCPcomponentLib
            TextToCheck = .how2get1_Edit.Text
            ControlBeingChecked = .how2get1_Edit
            .btnSpellChkr.Enabled = True
        End With 'oNCPcomponentLib

    End Sub 'ActionOnHow2get1_Edit_GotFocus

    Friend Sub ActionOn_Edit1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs)

        With oNCPcomponentLib
            TextToCheck = .Edit1.Text
            ControlBeingChecked = .Edit1
            .btnSpellChkr.Enabled = True
        End With 'oNCPcomponentLib

    End Sub 'ActionOnEdit1_GotFocus

    Friend Sub ActionDisableSpellChkr(ByVal sender As Object, ByVal e As System.EventArgs)

        oNCPcomponentLib.btnSpellChkr.Enabled = False

    End Sub 'ActionDisableSpellChkr

    Friend Sub ActionOn_Combo1_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        If Not InInit Then
            Dim z As Integer
            For z = 0 To allStaff.GetUpperBound(0)
                If allStaff(z).StaffName.Trim = oNCPcomponentLib.Combo1.Text.Trim Then
                    dsInterventions.Tables(0).Rows(oNCPcomponentLib.GSel2.DataGrid.CurrentRowIndex)(8) = allStaff(z).StaffKey
                    Exit For
                End If 'allStaff(z).StaffName.Trim = oNCPcomponentLib.Combo1.Text.Trim
            Next 'z
        End If 'Not InInit

    End Sub 'ActionOnCombo1_SelectedIndexChanged

    Friend Sub ActionSignoffCycle(ByVal sender As System.Object, ByVal e As System.EventArgs)

        signoff_cyclerefresh()
        signoff_cycleme()

    End Sub 'ActionSignoffCycle

    Friend Sub ActionDoneCycle(ByVal sender As System.Object, ByVal e As System.EventArgs)

        done_cyclerefresh()
        done_cycleme()

    End Sub 'ActionDoneCycle

    Friend Sub ActionOn_Combo6_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs)

        dsInterventions.Tables(0).Rows(oNCPcomponentLib.GSel3.DataGrid.CurrentRowIndex)(28) = trainobjray(oNCPcomponentLib.Combo6.SelectedIndex, 1)

    End Sub 'ActionOnCombo6_SelectedIndexChanged

    Friend Sub ActionOn_Command1_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        FromNCompLib = True
        TrainObjKey = 0
        'do form proglib
        Dim ProgLibForm As ProgLib
        ProgLibForm.ShowDialog()

    End Sub 'ActionOnCommand1_Click

    Friend Sub ActionOn_Command2_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        FromNCompLib = True
        TrainObjKey = dsInterventions.Tables(0).Rows(oNCPcomponentLib.GSel3.DataGrid.CurrentRowIndex)(28)
        'do form proglib
        Dim ProgLibForm As ProgLib
        ProgLibForm.ShowDialog()

    End Sub 'ActionOnCommand2_Click

    Friend Sub ActionOn_Apply_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oNCPcomponentLib
            Try
                .BindingContext(dsConditions.Tables("Conditions")).EndCurrentEdit()
                daConditions.Update(dsConditions.Tables("Conditions"))
            Catch ex As Exception
                MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
            Try
                ConditionsTrans.Commit()
                ConditionsTransCommitted = True
            Catch ex As Exception
                MsgBox("Unable to save Conditions changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
            dsConditions.Tables("Conditions").Rows(.GSel1.DataGrid.CurrentRowIndex).AcceptChanges()

            dropconn(ConditionsConnection)
            dsConditions.Clear()
            LoadConditionsData()

            Try
                .BindingContext(dsICD9.Tables("ICD9")).EndCurrentEdit()
                daICD9.Update(dsICD9.Tables("ICD9"))
            Catch ex As Exception
                MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
            Try
                ICD9Trans.Commit()
                ICD9TransCommitted = True
            Catch ex As Exception
                MsgBox("Unable to save ICD9 changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
            dsICD9.Tables("ICD9").Rows(.GSel1.DataGrid.CurrentRowIndex).AcceptChanges()

            dropconn(ICD9Connection)
            dsICD9.Clear()
            LoadICD9Data()

            Try
                .BindingContext(dsInterventions.Tables("Interventions")).EndCurrentEdit()
                daInterventions.Update(dsInterventions.Tables("Interventions"))
            Catch ex As Exception
                MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
            Try
                InterventionsTrans.Commit()
                InterventionsTransCommitted = True
            Catch ex As Exception
                MsgBox("Unable to save Interventions changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
            dsInterventions.Tables("Interventions").Rows(.GSel1.DataGrid.CurrentRowIndex).AcceptChanges()

            dropconn(InterventionsConnection)
            dsInterventions.Clear()
            LoadInterventionData()

            Try
                .BindingContext(dsPlanItems.Tables("PlanItems")).EndCurrentEdit()
                daPlanItems.Update(dsPlanItems.Tables("PlanItems"))
            Catch ex As Exception
                MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
            Try
                PlanItemsTrans.Commit()
                PlanItemsTransCommitted = True
            Catch ex As Exception
                MsgBox("Unable to save PlanItems changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
            dsPlanItems.Tables("PlanItems").Rows(.GSel1.DataGrid.CurrentRowIndex).AcceptChanges()

            dropconn(PlanItemsConnection)
            dsPlanItems.Clear()
            LoadPlanningItemsData()
        End With 'oNCPcomponentLib

    End Sub 'ActionOnApplyClick

    Friend Sub ActionOn_Ok_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)

        With oNCPcomponentLib
            Try
                .BindingContext(dsConditions.Tables("Conditions")).EndCurrentEdit()
                daConditions.Update(dsConditions.Tables("Conditions"))
            Catch ex As Exception
                MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
            Try
                ConditionsTrans.Commit()
                ConditionsTransCommitted = True
            Catch ex As Exception
                MsgBox("Unable to save Conditions changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
            dsConditions.Tables("Conditions").Rows(.GSel1.DataGrid.CurrentRowIndex).AcceptChanges()


            Try
                .BindingContext(dsICD9.Tables("ICD9")).EndCurrentEdit()
                daICD9.Update(dsICD9.Tables("ICD9"))
            Catch ex As Exception
                MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
            Try
                ICD9Trans.Commit()
                ICD9TransCommitted = True
            Catch ex As Exception
                MsgBox("Unable to save ICD9 changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
            dsICD9.Tables("ICD9").Rows(.GSel1.DataGrid.CurrentRowIndex).AcceptChanges()




            Try
                .BindingContext(dsInterventions.Tables("Interventions")).EndCurrentEdit()
                daInterventions.Update(dsInterventions.Tables("Interventions"))
            Catch ex As Exception
                MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
            Try
                InterventionsTrans.Commit()
                InterventionsTransCommitted = True
            Catch ex As Exception
                MsgBox("Unable to save Interventions changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
            dsInterventions.Tables("Interventions").Rows(.GSel1.DataGrid.CurrentRowIndex).AcceptChanges()


            Try
                .BindingContext(dsPlanItems.Tables("PlanItems")).EndCurrentEdit()
                daPlanItems.Update(dsPlanItems.Tables("PlanItems"))
            Catch ex As Exception
                MsgBox("Unable to save changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
            Try
                PlanItemsTrans.Commit()
                PlanItemsTransCommitted = True
            Catch ex As Exception
                MsgBox("Unable to save PlanItems changes! " & ex.Source & ": " & ex.Message, MsgBoxStyle.OkOnly)
            End Try
            dsPlanItems.Tables("PlanItems").Rows(.GSel1.DataGrid.CurrentRowIndex).AcceptChanges()
        End With 'oNCPcomponentLib

        dsConditions.Clear()
        dsConditions.Dispose()
        dsConditions = Nothing
        daConditions.Dispose()
        daConditions = Nothing

        dsICD9.Clear()
        dsICD9.Dispose()
        dsICD9 = Nothing
        daICD9.Dispose()
        daICD9 = Nothing

        dsInterventions.Clear()
        dsInterventions.Dispose()
        dsInterventions = Nothing
        daInterventions.Dispose()
        daInterventions = Nothing

        dsPlanItems.Clear()
        dsPlanItems.Dispose()
        dsPlanItems = Nothing
        daPlanItems.Dispose()
        daPlanItems = Nothing
        FromNCompLib = False

    End Sub 'ActionOnOkClick

    Friend Sub ActionOn_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)
        Canceling = True
        ConditionsTrans.Rollback()
        InterventionsTrans.Rollback()
        ICD9Trans.Rollback()
        PlanItemsTrans.Rollback()
        dsConditions.Clear()
        dsConditions.Dispose()
        dsConditions = Nothing
        daConditions.Dispose()
        daConditions = Nothing

        dsICD9.Clear()
        dsICD9.Dispose()
        dsICD9 = Nothing
        daICD9.Dispose()
        daICD9 = Nothing

        dsInterventions.Clear()
        dsInterventions.Dispose()
        dsInterventions = Nothing
        daInterventions.Dispose()
        daInterventions = Nothing

        dsPlanItems.Clear()
        dsPlanItems.Dispose()
        dsPlanItems = Nothing
        daPlanItems.Dispose()
        daPlanItems = Nothing
        FromNCompLib = False

    End Sub 'ActionOnCancelClick

End Class
