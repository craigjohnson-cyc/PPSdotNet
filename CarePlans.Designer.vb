<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class CarePlans
    Inherits PPSmain.gForm

    'Form overrides dispose to clean up the component list.
    <System.Diagnostics.DebuggerNonUserCode()> _
    Protected Overrides Sub Dispose(ByVal disposing As Boolean)
        If disposing AndAlso components IsNot Nothing Then
            components.Dispose()
        End If
        MyBase.Dispose(disposing)
    End Sub

    'Required by the Windows Form Designer
    Private components As System.ComponentModel.IContainer

    'NOTE: The following procedure is required by the Windows Form Designer
    'It can be modified using the Windows Form Designer.  
    'Do not modify it using the code editor.
    <System.Diagnostics.DebuggerStepThrough()> _
    Private Sub InitializeComponent()
        Me.g1Cancel = New System.Windows.Forms.Button
        Me.g1Ok = New System.Windows.Forms.Button
        Me.g1Delete = New System.Windows.Forms.Button
        Me.g1Edit = New System.Windows.Forms.Button
        Me.g1Insert = New System.Windows.Forms.Button
        Me.DataGrid1 = New System.Windows.Forms.DataGrid
        Me.TabControl1 = New System.Windows.Forms.TabControl
        Me.TabPage1 = New System.Windows.Forms.TabPage
        Me.Edit5 = New PPSmain.HTextBox
        Me.Edit4 = New PPSmain.HTextBox
        Me.Edit3 = New PPSmain.HTextBox
        Me.Edit2 = New PPSmain.HTextBox
        Me.Edit1 = New PPSmain.HTextBox
        Me.Edit6 = New PPSmain.HTextBox
        Me.Label10 = New System.Windows.Forms.Label
        Me.Combo1 = New System.Windows.Forms.ComboBox
        Me.Label9 = New System.Windows.Forms.Label
        Me.CompDate = New System.Windows.Forms.DateTimePicker
        Me.EndDate = New System.Windows.Forms.DateTimePicker
        Me.StartDate = New System.Windows.Forms.DateTimePicker
        Me.Label8 = New System.Windows.Forms.Label
        Me.Label7 = New System.Windows.Forms.Label
        Me.Label6 = New System.Windows.Forms.Label
        Me.Label5 = New System.Windows.Forms.Label
        Me.Label4 = New System.Windows.Forms.Label
        Me.Label3 = New System.Windows.Forms.Label
        Me.Label2 = New System.Windows.Forms.Label
        Me.Label1 = New System.Windows.Forms.Label
        Me.TabPage2 = New System.Windows.Forms.TabPage
        Me.GroupBox2 = New System.Windows.Forms.GroupBox
        Me.DiseaseList = New System.Windows.Forms.CheckedListBox
        Me.Label11 = New System.Windows.Forms.Label
        Me.Label12 = New System.Windows.Forms.Label
        Me.GroupBox1 = New System.Windows.Forms.GroupBox
        Me.Label13 = New System.Windows.Forms.Label
        Me.ConditionList = New System.Windows.Forms.CheckedListBox
        Me.Label14 = New System.Windows.Forms.Label
        Me.TabPage3 = New System.Windows.Forms.TabPage
        Me.Label17 = New System.Windows.Forms.Label
        Me.Label15 = New System.Windows.Forms.Label
        Me.PlanningList = New System.Windows.Forms.CheckedListBox
        Me.TabPage4 = New System.Windows.Forms.TabPage
        Me.Label18 = New System.Windows.Forms.Label
        Me.Button1 = New System.Windows.Forms.Button
        Me.Label16 = New System.Windows.Forms.Label
        Me.IntervList = New System.Windows.Forms.CheckedListBox
        CType(Me.DataGrid1, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.TabControl1.SuspendLayout()
        Me.TabPage1.SuspendLayout()
        Me.TabPage2.SuspendLayout()
        Me.GroupBox2.SuspendLayout()
        Me.GroupBox1.SuspendLayout()
        Me.TabPage3.SuspendLayout()
        Me.TabPage4.SuspendLayout()
        Me.SuspendLayout()
        '
        'g1Cancel
        '
        Me.g1Cancel.Location = New System.Drawing.Point(257, 148)
        Me.g1Cancel.Name = "g1Cancel"
        Me.g1Cancel.Size = New System.Drawing.Size(60, 24)
        Me.g1Cancel.TabIndex = 62
        Me.g1Cancel.Text = "Cancel"
        '
        'g1Ok
        '
        Me.g1Ok.Location = New System.Drawing.Point(198, 148)
        Me.g1Ok.Name = "g1Ok"
        Me.g1Ok.Size = New System.Drawing.Size(60, 24)
        Me.g1Ok.TabIndex = 61
        Me.g1Ok.Text = "OK"
        '
        'g1Delete
        '
        Me.g1Delete.Location = New System.Drawing.Point(138, 148)
        Me.g1Delete.Name = "g1Delete"
        Me.g1Delete.Size = New System.Drawing.Size(60, 24)
        Me.g1Delete.TabIndex = 60
        Me.g1Delete.Text = "Delete"
        '
        'g1Edit
        '
        Me.g1Edit.Location = New System.Drawing.Point(79, 148)
        Me.g1Edit.Name = "g1Edit"
        Me.g1Edit.Size = New System.Drawing.Size(60, 24)
        Me.g1Edit.TabIndex = 59
        Me.g1Edit.Text = "Edit"
        '
        'g1Insert
        '
        Me.g1Insert.Location = New System.Drawing.Point(19, 148)
        Me.g1Insert.Name = "g1Insert"
        Me.g1Insert.Size = New System.Drawing.Size(60, 24)
        Me.g1Insert.TabIndex = 58
        Me.g1Insert.Text = "Insert"
        '
        'DataGrid1
        '
        Me.DataGrid1.BackgroundColor = System.Drawing.SystemColors.Control
        Me.DataGrid1.DataMember = ""
        Me.DataGrid1.HeaderForeColor = System.Drawing.SystemColors.ControlText
        Me.DataGrid1.Location = New System.Drawing.Point(14, 4)
        Me.DataGrid1.Name = "DataGrid1"
        Me.DataGrid1.Size = New System.Drawing.Size(768, 145)
        Me.DataGrid1.TabIndex = 57
        '
        'TabControl1
        '
        Me.TabControl1.Controls.Add(Me.TabPage1)
        Me.TabControl1.Controls.Add(Me.TabPage2)
        Me.TabControl1.Controls.Add(Me.TabPage3)
        Me.TabControl1.Controls.Add(Me.TabPage4)
        Me.TabControl1.Location = New System.Drawing.Point(10, 175)
        Me.TabControl1.Name = "TabControl1"
        Me.TabControl1.SelectedIndex = 0
        Me.TabControl1.Size = New System.Drawing.Size(776, 365)
        Me.TabControl1.TabIndex = 63
        '
        'TabPage1
        '
        Me.TabPage1.BackColor = System.Drawing.SystemColors.Control
        Me.TabPage1.Controls.Add(Me.Edit5)
        Me.TabPage1.Controls.Add(Me.Edit4)
        Me.TabPage1.Controls.Add(Me.Edit3)
        Me.TabPage1.Controls.Add(Me.Edit2)
        Me.TabPage1.Controls.Add(Me.Edit1)
        Me.TabPage1.Controls.Add(Me.Edit6)
        Me.TabPage1.Controls.Add(Me.Label10)
        Me.TabPage1.Controls.Add(Me.Combo1)
        Me.TabPage1.Controls.Add(Me.Label9)
        Me.TabPage1.Controls.Add(Me.CompDate)
        Me.TabPage1.Controls.Add(Me.EndDate)
        Me.TabPage1.Controls.Add(Me.StartDate)
        Me.TabPage1.Controls.Add(Me.Label8)
        Me.TabPage1.Controls.Add(Me.Label7)
        Me.TabPage1.Controls.Add(Me.Label6)
        Me.TabPage1.Controls.Add(Me.Label5)
        Me.TabPage1.Controls.Add(Me.Label4)
        Me.TabPage1.Controls.Add(Me.Label3)
        Me.TabPage1.Controls.Add(Me.Label2)
        Me.TabPage1.Controls.Add(Me.Label1)
        Me.TabPage1.Location = New System.Drawing.Point(4, 22)
        Me.TabPage1.Name = "TabPage1"
        Me.TabPage1.Padding = New System.Windows.Forms.Padding(3)
        Me.TabPage1.Size = New System.Drawing.Size(768, 339)
        Me.TabPage1.TabIndex = 0
        Me.TabPage1.Text = "Nursing Care Plan"
        '
        'Edit5
        '
        Me.Edit5.AcceptsReturn = True
        Me.Edit5.AcceptsTab = True
        Me.Edit5.BackColor = System.Drawing.Color.White
        Me.Edit5.Location = New System.Drawing.Point(9, 278)
        Me.Edit5.Multiline = True
        Me.Edit5.Name = "Edit5"
        Me.Edit5.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.Edit5.Size = New System.Drawing.Size(360, 54)
        Me.Edit5.TabIndex = 24
        '
        'Edit4
        '
        Me.Edit4.AcceptsReturn = True
        Me.Edit4.AcceptsTab = True
        Me.Edit4.BackColor = System.Drawing.Color.White
        Me.Edit4.Location = New System.Drawing.Point(395, 207)
        Me.Edit4.Multiline = True
        Me.Edit4.Name = "Edit4"
        Me.Edit4.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.Edit4.Size = New System.Drawing.Size(360, 54)
        Me.Edit4.TabIndex = 23
        '
        'Edit3
        '
        Me.Edit3.AcceptsReturn = True
        Me.Edit3.AcceptsTab = True
        Me.Edit3.BackColor = System.Drawing.Color.White
        Me.Edit3.Location = New System.Drawing.Point(9, 206)
        Me.Edit3.Multiline = True
        Me.Edit3.Name = "Edit3"
        Me.Edit3.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.Edit3.Size = New System.Drawing.Size(360, 54)
        Me.Edit3.TabIndex = 22
        '
        'Edit2
        '
        Me.Edit2.AcceptsReturn = True
        Me.Edit2.AcceptsTab = True
        Me.Edit2.BackColor = System.Drawing.Color.White
        Me.Edit2.Location = New System.Drawing.Point(395, 133)
        Me.Edit2.Multiline = True
        Me.Edit2.Name = "Edit2"
        Me.Edit2.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.Edit2.Size = New System.Drawing.Size(360, 54)
        Me.Edit2.TabIndex = 21
        '
        'Edit1
        '
        Me.Edit1.AcceptsReturn = True
        Me.Edit1.AcceptsTab = True
        Me.Edit1.BackColor = System.Drawing.Color.White
        Me.Edit1.Location = New System.Drawing.Point(9, 132)
        Me.Edit1.Multiline = True
        Me.Edit1.Name = "Edit1"
        Me.Edit1.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.Edit1.Size = New System.Drawing.Size(360, 54)
        Me.Edit1.TabIndex = 20
        '
        'Edit6
        '
        Me.Edit6.AcceptsReturn = True
        Me.Edit6.AcceptsTab = True
        Me.Edit6.BackColor = System.Drawing.Color.White
        Me.Edit6.Location = New System.Drawing.Point(104, 60)
        Me.Edit6.Multiline = True
        Me.Edit6.Name = "Edit6"
        Me.Edit6.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.Edit6.Size = New System.Drawing.Size(651, 54)
        Me.Edit6.TabIndex = 19
        '
        'Label10
        '
        Me.Label10.AutoSize = True
        Me.Label10.Location = New System.Drawing.Point(62, 60)
        Me.Label10.Name = "Label10"
        Me.Label10.Size = New System.Drawing.Size(38, 13)
        Me.Label10.TabIndex = 18
        Me.Label10.Text = "Notes:"
        '
        'Combo1
        '
        Me.Combo1.FormattingEnabled = True
        Me.Combo1.Location = New System.Drawing.Point(125, 32)
        Me.Combo1.Name = "Combo1"
        Me.Combo1.Size = New System.Drawing.Size(307, 21)
        Me.Combo1.TabIndex = 17
        '
        'Label9
        '
        Me.Label9.AutoSize = True
        Me.Label9.Location = New System.Drawing.Point(6, 32)
        Me.Label9.Name = "Label9"
        Me.Label9.Size = New System.Drawing.Size(104, 13)
        Me.Label9.TabIndex = 16
        Me.Label9.Text = "Responsible Person:"
        '
        'CompDate
        '
        Me.CompDate.Format = System.Windows.Forms.DateTimePickerFormat.[Short]
        Me.CompDate.Location = New System.Drawing.Point(567, 5)
        Me.CompDate.Name = "CompDate"
        Me.CompDate.Size = New System.Drawing.Size(132, 20)
        Me.CompDate.TabIndex = 15
        '
        'EndDate
        '
        Me.EndDate.Format = System.Windows.Forms.DateTimePickerFormat.[Short]
        Me.EndDate.Location = New System.Drawing.Point(301, 5)
        Me.EndDate.Name = "EndDate"
        Me.EndDate.Size = New System.Drawing.Size(132, 20)
        Me.EndDate.TabIndex = 14
        '
        'StartDate
        '
        Me.StartDate.Format = System.Windows.Forms.DateTimePickerFormat.[Short]
        Me.StartDate.Location = New System.Drawing.Point(76, 5)
        Me.StartDate.Name = "StartDate"
        Me.StartDate.Size = New System.Drawing.Size(132, 20)
        Me.StartDate.TabIndex = 13
        '
        'Label8
        '
        Me.Label8.AutoSize = True
        Me.Label8.Location = New System.Drawing.Point(465, 5)
        Me.Label8.Name = "Label8"
        Me.Label8.Size = New System.Drawing.Size(86, 13)
        Me.Label8.TabIndex = 12
        Me.Label8.Text = "Completed Date:"
        '
        'Label7
        '
        Me.Label7.AutoSize = True
        Me.Label7.Location = New System.Drawing.Point(217, 5)
        Me.Label7.Name = "Label7"
        Me.Label7.Size = New System.Drawing.Size(55, 13)
        Me.Label7.TabIndex = 11
        Me.Label7.Text = "End Date:"
        '
        'Label6
        '
        Me.Label6.AutoSize = True
        Me.Label6.Location = New System.Drawing.Point(6, 5)
        Me.Label6.Name = "Label6"
        Me.Label6.Size = New System.Drawing.Size(58, 13)
        Me.Label6.TabIndex = 10
        Me.Label6.Text = "Start Date:"
        '
        'Label5
        '
        Me.Label5.AutoSize = True
        Me.Label5.Location = New System.Drawing.Point(6, 263)
        Me.Label5.Name = "Label5"
        Me.Label5.Size = New System.Drawing.Size(60, 13)
        Me.Label5.TabIndex = 9
        Me.Label5.Text = "Evaluation:"
        '
        'Label4
        '
        Me.Label4.AutoSize = True
        Me.Label4.Location = New System.Drawing.Point(392, 191)
        Me.Label4.Name = "Label4"
        Me.Label4.Size = New System.Drawing.Size(95, 13)
        Me.Label4.TabIndex = 8
        Me.Label4.Text = "Nursing Diagnosis:"
        '
        'Label3
        '
        Me.Label3.AutoSize = True
        Me.Label3.Location = New System.Drawing.Point(6, 191)
        Me.Label3.Name = "Label3"
        Me.Label3.Size = New System.Drawing.Size(89, 13)
        Me.Label3.TabIndex = 7
        Me.Label3.Text = "Possible Etiology:"
        '
        'Label2
        '
        Me.Label2.AutoSize = True
        Me.Label2.Location = New System.Drawing.Point(392, 117)
        Me.Label2.Name = "Label2"
        Me.Label2.Size = New System.Drawing.Size(81, 13)
        Me.Label2.TabIndex = 6
        Me.Label2.Text = "Objective Data:"
        '
        'Label1
        '
        Me.Label1.AutoSize = True
        Me.Label1.Location = New System.Drawing.Point(6, 117)
        Me.Label1.Name = "Label1"
        Me.Label1.Size = New System.Drawing.Size(86, 13)
        Me.Label1.TabIndex = 5
        Me.Label1.Text = "Subjective Data:"
        '
        'TabPage2
        '
        Me.TabPage2.BackColor = System.Drawing.SystemColors.Control
        Me.TabPage2.Controls.Add(Me.GroupBox2)
        Me.TabPage2.Controls.Add(Me.GroupBox1)
        Me.TabPage2.Location = New System.Drawing.Point(4, 22)
        Me.TabPage2.Name = "TabPage2"
        Me.TabPage2.Padding = New System.Windows.Forms.Padding(3)
        Me.TabPage2.Size = New System.Drawing.Size(768, 339)
        Me.TabPage2.TabIndex = 1
        Me.TabPage2.Text = "Conditions and Diseases"
        '
        'GroupBox2
        '
        Me.GroupBox2.Controls.Add(Me.DiseaseList)
        Me.GroupBox2.Controls.Add(Me.Label11)
        Me.GroupBox2.Controls.Add(Me.Label12)
        Me.GroupBox2.Location = New System.Drawing.Point(391, 11)
        Me.GroupBox2.Name = "GroupBox2"
        Me.GroupBox2.Size = New System.Drawing.Size(368, 316)
        Me.GroupBox2.TabIndex = 3
        Me.GroupBox2.TabStop = False
        '
        'DiseaseList
        '
        Me.DiseaseList.Font = New System.Drawing.Font("Courier New", 8.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.DiseaseList.FormattingEnabled = True
        Me.DiseaseList.Location = New System.Drawing.Point(11, 43)
        Me.DiseaseList.Name = "DiseaseList"
        Me.DiseaseList.Size = New System.Drawing.Size(351, 259)
        Me.DiseaseList.TabIndex = 5
        '
        'Label11
        '
        Me.Label11.AutoSize = True
        Me.Label11.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, CType((System.Drawing.FontStyle.Italic Or System.Drawing.FontStyle.Underline), System.Drawing.FontStyle), System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label11.Location = New System.Drawing.Point(8, 27)
        Me.Label11.Name = "Label11"
        Me.Label11.Size = New System.Drawing.Size(106, 13)
        Me.Label11.TabIndex = 4
        Me.Label11.Text = "(Check all that apply)"
        '
        'Label12
        '
        Me.Label12.Location = New System.Drawing.Point(11, 14)
        Me.Label12.Name = "Label12"
        Me.Label12.Size = New System.Drawing.Size(351, 13)
        Me.Label12.TabIndex = 1
        Me.Label12.Text = "Diseases Relevant to"
        Me.Label12.TextAlign = System.Drawing.ContentAlignment.TopCenter
        '
        'GroupBox1
        '
        Me.GroupBox1.Controls.Add(Me.Label13)
        Me.GroupBox1.Controls.Add(Me.ConditionList)
        Me.GroupBox1.Controls.Add(Me.Label14)
        Me.GroupBox1.Location = New System.Drawing.Point(10, 11)
        Me.GroupBox1.Name = "GroupBox1"
        Me.GroupBox1.Size = New System.Drawing.Size(368, 316)
        Me.GroupBox1.TabIndex = 2
        Me.GroupBox1.TabStop = False
        '
        'Label13
        '
        Me.Label13.AutoSize = True
        Me.Label13.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, CType((System.Drawing.FontStyle.Italic Or System.Drawing.FontStyle.Underline), System.Drawing.FontStyle), System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label13.Location = New System.Drawing.Point(8, 27)
        Me.Label13.Name = "Label13"
        Me.Label13.Size = New System.Drawing.Size(106, 13)
        Me.Label13.TabIndex = 3
        Me.Label13.Text = "(Check all that apply)"
        '
        'ConditionList
        '
        Me.ConditionList.Font = New System.Drawing.Font("Courier New", 8.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.ConditionList.FormattingEnabled = True
        Me.ConditionList.Location = New System.Drawing.Point(11, 43)
        Me.ConditionList.Name = "ConditionList"
        Me.ConditionList.Size = New System.Drawing.Size(351, 259)
        Me.ConditionList.TabIndex = 1
        '
        'Label14
        '
        Me.Label14.Location = New System.Drawing.Point(11, 13)
        Me.Label14.Name = "Label14"
        Me.Label14.Size = New System.Drawing.Size(351, 13)
        Me.Label14.TabIndex = 0
        Me.Label14.Text = "Conditions Relevant to"
        Me.Label14.TextAlign = System.Drawing.ContentAlignment.TopCenter
        '
        'TabPage3
        '
        Me.TabPage3.BackColor = System.Drawing.SystemColors.Control
        Me.TabPage3.Controls.Add(Me.Label17)
        Me.TabPage3.Controls.Add(Me.Label15)
        Me.TabPage3.Controls.Add(Me.PlanningList)
        Me.TabPage3.Location = New System.Drawing.Point(4, 22)
        Me.TabPage3.Name = "TabPage3"
        Me.TabPage3.Size = New System.Drawing.Size(768, 339)
        Me.TabPage3.TabIndex = 2
        Me.TabPage3.Text = "Planning"
        '
        'Label17
        '
        Me.Label17.Location = New System.Drawing.Point(8, 3)
        Me.Label17.Name = "Label17"
        Me.Label17.Size = New System.Drawing.Size(749, 13)
        Me.Label17.TabIndex = 5
        Me.Label17.Text = "Planning Items Relevant to"
        Me.Label17.TextAlign = System.Drawing.ContentAlignment.TopCenter
        '
        'Label15
        '
        Me.Label15.AutoSize = True
        Me.Label15.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label15.Location = New System.Drawing.Point(11, 17)
        Me.Label15.Name = "Label15"
        Me.Label15.Size = New System.Drawing.Size(106, 13)
        Me.Label15.TabIndex = 4
        Me.Label15.Text = "(Check all that apply)"
        '
        'PlanningList
        '
        Me.PlanningList.ColumnWidth = 350
        Me.PlanningList.Font = New System.Drawing.Font("Courier New", 8.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.PlanningList.FormattingEnabled = True
        Me.PlanningList.Location = New System.Drawing.Point(11, 32)
        Me.PlanningList.Name = "PlanningList"
        Me.PlanningList.Size = New System.Drawing.Size(746, 289)
        Me.PlanningList.TabIndex = 3
        '
        'TabPage4
        '
        Me.TabPage4.BackColor = System.Drawing.SystemColors.Control
        Me.TabPage4.Controls.Add(Me.Label18)
        Me.TabPage4.Controls.Add(Me.Button1)
        Me.TabPage4.Controls.Add(Me.Label16)
        Me.TabPage4.Controls.Add(Me.IntervList)
        Me.TabPage4.Location = New System.Drawing.Point(4, 22)
        Me.TabPage4.Name = "TabPage4"
        Me.TabPage4.Size = New System.Drawing.Size(768, 339)
        Me.TabPage4.TabIndex = 3
        Me.TabPage4.Text = "Interventions"
        '
        'Label18
        '
        Me.Label18.Location = New System.Drawing.Point(10, 6)
        Me.Label18.Name = "Label18"
        Me.Label18.Size = New System.Drawing.Size(749, 13)
        Me.Label18.TabIndex = 12
        Me.Label18.Text = "Interventions Relevant to"
        Me.Label18.TextAlign = System.Drawing.ContentAlignment.TopCenter
        '
        'Button1
        '
        Me.Button1.Location = New System.Drawing.Point(292, 313)
        Me.Button1.Name = "Button1"
        Me.Button1.Size = New System.Drawing.Size(135, 23)
        Me.Button1.TabIndex = 11
        Me.Button1.Text = "Go To"
        Me.Button1.UseVisualStyleBackColor = True
        '
        'Label16
        '
        Me.Label16.AutoSize = True
        Me.Label16.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label16.Location = New System.Drawing.Point(11, 20)
        Me.Label16.Name = "Label16"
        Me.Label16.Size = New System.Drawing.Size(106, 13)
        Me.Label16.TabIndex = 10
        Me.Label16.Text = "(Check all that apply)"
        '
        'IntervList
        '
        Me.IntervList.Font = New System.Drawing.Font("Courier New", 8.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.IntervList.FormattingEnabled = True
        Me.IntervList.Location = New System.Drawing.Point(11, 35)
        Me.IntervList.Name = "IntervList"
        Me.IntervList.ScrollAlwaysVisible = True
        Me.IntervList.Size = New System.Drawing.Size(746, 274)
        Me.IntervList.TabIndex = 9
        '
        'CarePlans
        '
        Me.ClientSize = New System.Drawing.Size(794, 568)
        Me.Controls.Add(Me.TabControl1)
        Me.Controls.Add(Me.g1Cancel)
        Me.Controls.Add(Me.g1Ok)
        Me.Controls.Add(Me.g1Delete)
        Me.Controls.Add(Me.g1Edit)
        Me.Controls.Add(Me.g1Insert)
        Me.Controls.Add(Me.DataGrid1)
        Me.Name = "CarePlans"
        Me.Controls.SetChildIndex(Me.DataGrid1, 0)
        Me.Controls.SetChildIndex(Me.g1Insert, 0)
        Me.Controls.SetChildIndex(Me.g1Edit, 0)
        Me.Controls.SetChildIndex(Me.g1Delete, 0)
        Me.Controls.SetChildIndex(Me.g1Ok, 0)
        Me.Controls.SetChildIndex(Me.g1Cancel, 0)
        Me.Controls.SetChildIndex(Me.TabControl1, 0)
        Me.Controls.SetChildIndex(Me.btnOK, 0)
        Me.Controls.SetChildIndex(Me.btnCancel, 0)
        Me.Controls.SetChildIndex(Me.btnApply, 0)
        Me.Controls.SetChildIndex(Me.btnSpellChkr, 0)
        CType(Me.DataGrid1, System.ComponentModel.ISupportInitialize).EndInit()
        Me.TabControl1.ResumeLayout(False)
        Me.TabPage1.ResumeLayout(False)
        Me.TabPage1.PerformLayout()
        Me.TabPage2.ResumeLayout(False)
        Me.GroupBox2.ResumeLayout(False)
        Me.GroupBox2.PerformLayout()
        Me.GroupBox1.ResumeLayout(False)
        Me.GroupBox1.PerformLayout()
        Me.TabPage3.ResumeLayout(False)
        Me.TabPage3.PerformLayout()
        Me.TabPage4.ResumeLayout(False)
        Me.TabPage4.PerformLayout()
        Me.ResumeLayout(False)

    End Sub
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
    Friend WithEvents Label5 As System.Windows.Forms.Label
    Friend WithEvents Label4 As System.Windows.Forms.Label
    Friend WithEvents Label3 As System.Windows.Forms.Label
    Friend WithEvents Label2 As System.Windows.Forms.Label
    Friend WithEvents Label1 As System.Windows.Forms.Label
    Friend WithEvents Label8 As System.Windows.Forms.Label
    Friend WithEvents Label7 As System.Windows.Forms.Label
    Friend WithEvents Label6 As System.Windows.Forms.Label
    Friend WithEvents Label10 As System.Windows.Forms.Label
    Friend WithEvents Combo1 As System.Windows.Forms.ComboBox
    Friend WithEvents Label9 As System.Windows.Forms.Label
    Friend WithEvents CompDate As System.Windows.Forms.DateTimePicker
    Friend WithEvents EndDate As System.Windows.Forms.DateTimePicker
    Friend WithEvents StartDate As System.Windows.Forms.DateTimePicker
    Friend WithEvents Edit5 As HTextBox
    Friend WithEvents Edit4 As HTextBox
    Friend WithEvents Edit3 As HTextBox
    Friend WithEvents Edit2 As HTextBox
    Friend WithEvents Edit1 As HTextBox
    Friend WithEvents Edit6 As HTextBox
    Friend WithEvents GroupBox2 As System.Windows.Forms.GroupBox
    Friend WithEvents DiseaseList As System.Windows.Forms.CheckedListBox
    Friend WithEvents Label11 As System.Windows.Forms.Label
    Friend WithEvents Label12 As System.Windows.Forms.Label
    Friend WithEvents GroupBox1 As System.Windows.Forms.GroupBox
    Friend WithEvents Label13 As System.Windows.Forms.Label
    Friend WithEvents ConditionList As System.Windows.Forms.CheckedListBox
    Friend WithEvents Label14 As System.Windows.Forms.Label
    Friend WithEvents Label15 As System.Windows.Forms.Label
    Friend WithEvents PlanningList As System.Windows.Forms.CheckedListBox
    Friend WithEvents Button1 As System.Windows.Forms.Button
    Friend WithEvents Label16 As System.Windows.Forms.Label
    Friend WithEvents IntervList As System.Windows.Forms.CheckedListBox
    Friend WithEvents Label17 As System.Windows.Forms.Label
    Friend WithEvents Label18 As System.Windows.Forms.Label

    'Public Sub New()

    '    ' This call is required by the Windows Form Designer.
    '    InitializeComponent()

    '    ' Add any initialization after the InitializeComponent() call.
    '    cusBehaviorCarePlans = New cusBehaviorCarePlans

    'End Sub

    Public Sub New(ByRef pCarePlanPage As String)
        MyBase.new()
        CarePlanPage = pCarePlanPage
        'This call is required by the Windows Form Designer.
        InitializeComponent()
        'Add any initialization after the InitializeComponent() call
        ' cusBehaviorCarePlans = New cusBehaviorCarePlans

    End Sub
End Class
