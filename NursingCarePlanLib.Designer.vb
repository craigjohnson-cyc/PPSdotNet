<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class NursingCarePlanLib
    Inherits PPSmain.gForm


    Public Sub New()
        MyBase.New()

        'This call is required by the Windows Form Designer.
        InitializeComponent()

        'Add any initialization after the InitializeComponent() call
        'cusBehaviorNursingCarePlanLib = New cusBehaviorNursingCarePlanLib

    End Sub

    'Form overrides dispose to clean up the component list.
    Protected Overloads Overrides Sub Dispose(ByVal disposing As Boolean)
        If disposing Then
            If Not (components Is Nothing) Then
                components.Dispose()
            End If
        End If
        MyBase.Dispose(disposing)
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
    'Required by the Windows Form Designer
    Private components As System.ComponentModel.IContainer

    'NOTE: The following procedure is required by the Windows Form Designer
    'It can be modified using the Windows Form Designer.  
    'Do not modify it using the code editor.
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()
        Dim resources As System.ComponentModel.ComponentResourceManager = New System.ComponentModel.ComponentResourceManager(GetType(NursingCarePlanLib))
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
        Me.Label5 = New System.Windows.Forms.Label
        Me.Label4 = New System.Windows.Forms.Label
        Me.Label3 = New System.Windows.Forms.Label
        Me.Label2 = New System.Windows.Forms.Label
        Me.Label1 = New System.Windows.Forms.Label
        Me.TabPage2 = New System.Windows.Forms.TabPage
        Me.GroupBox2 = New System.Windows.Forms.GroupBox
        Me.List3 = New System.Windows.Forms.CheckedListBox
        Me.Label9 = New System.Windows.Forms.Label
        Me.Label7 = New System.Windows.Forms.Label
        Me.GroupBox1 = New System.Windows.Forms.GroupBox
        Me.Label8 = New System.Windows.Forms.Label
        Me.List1 = New System.Windows.Forms.CheckedListBox
        Me.Label6 = New System.Windows.Forms.Label
        Me.TabPage3 = New System.Windows.Forms.TabPage
        Me.Label10 = New System.Windows.Forms.Label
        Me.ListBox2 = New System.Windows.Forms.CheckedListBox
        Me.TabPage4 = New System.Windows.Forms.TabPage
        Me.Label13 = New System.Windows.Forms.Label
        Me.ListBox3 = New System.Windows.Forms.CheckedListBox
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
        Me.g1Cancel.Location = New System.Drawing.Point(250, 147)
        Me.g1Cancel.Name = "g1Cancel"
        Me.g1Cancel.Size = New System.Drawing.Size(60, 24)
        Me.g1Cancel.TabIndex = 56
        Me.g1Cancel.Text = "Cancel"
        '
        'g1Ok
        '
        Me.g1Ok.Location = New System.Drawing.Point(191, 147)
        Me.g1Ok.Name = "g1Ok"
        Me.g1Ok.Size = New System.Drawing.Size(60, 24)
        Me.g1Ok.TabIndex = 55
        Me.g1Ok.Text = "OK"
        '
        'g1Delete
        '
        Me.g1Delete.Location = New System.Drawing.Point(131, 147)
        Me.g1Delete.Name = "g1Delete"
        Me.g1Delete.Size = New System.Drawing.Size(60, 24)
        Me.g1Delete.TabIndex = 54
        Me.g1Delete.Text = "Delete"
        '
        'g1Edit
        '
        Me.g1Edit.Location = New System.Drawing.Point(72, 147)
        Me.g1Edit.Name = "g1Edit"
        Me.g1Edit.Size = New System.Drawing.Size(60, 24)
        Me.g1Edit.TabIndex = 53
        Me.g1Edit.Text = "Edit"
        '
        'g1Insert
        '
        Me.g1Insert.Location = New System.Drawing.Point(12, 147)
        Me.g1Insert.Name = "g1Insert"
        Me.g1Insert.Size = New System.Drawing.Size(60, 24)
        Me.g1Insert.TabIndex = 52
        Me.g1Insert.Text = "Insert"
        '
        'DataGrid1
        '
        Me.DataGrid1.BackgroundColor = System.Drawing.SystemColors.Control
        Me.DataGrid1.DataMember = ""
        Me.DataGrid1.HeaderForeColor = System.Drawing.SystemColors.ControlText
        Me.DataGrid1.Location = New System.Drawing.Point(12, 3)
        Me.DataGrid1.Name = "DataGrid1"
        Me.DataGrid1.Size = New System.Drawing.Size(768, 145)
        Me.DataGrid1.TabIndex = 51
        '
        'TabControl1
        '
        Me.TabControl1.Controls.Add(Me.TabPage1)
        Me.TabControl1.Controls.Add(Me.TabPage2)
        Me.TabControl1.Controls.Add(Me.TabPage3)
        Me.TabControl1.Controls.Add(Me.TabPage4)
        Me.TabControl1.Location = New System.Drawing.Point(8, 175)
        Me.TabControl1.Name = "TabControl1"
        Me.TabControl1.SelectedIndex = 0
        Me.TabControl1.Size = New System.Drawing.Size(778, 362)
        Me.TabControl1.TabIndex = 57
        '
        'TabPage1
        '
        Me.TabPage1.BackColor = System.Drawing.SystemColors.Control
        Me.TabPage1.Controls.Add(Me.Edit5)
        Me.TabPage1.Controls.Add(Me.Edit4)
        Me.TabPage1.Controls.Add(Me.Edit3)
        Me.TabPage1.Controls.Add(Me.Edit2)
        Me.TabPage1.Controls.Add(Me.Edit1)
        Me.TabPage1.Controls.Add(Me.Label5)
        Me.TabPage1.Controls.Add(Me.Label4)
        Me.TabPage1.Controls.Add(Me.Label3)
        Me.TabPage1.Controls.Add(Me.Label2)
        Me.TabPage1.Controls.Add(Me.Label1)
        Me.TabPage1.Location = New System.Drawing.Point(4, 22)
        Me.TabPage1.Name = "TabPage1"
        Me.TabPage1.Padding = New System.Windows.Forms.Padding(3)
        Me.TabPage1.Size = New System.Drawing.Size(770, 336)
        Me.TabPage1.TabIndex = 0
        Me.TabPage1.Text = "Nursing Care Plan"
        '
        'Edit5
        '
        Me.Edit5.AcceptsReturn = True
        Me.Edit5.AcceptsTab = True
        Me.Edit5.BackColor = System.Drawing.Color.White
        Me.Edit5.Location = New System.Drawing.Point(10, 222)
        Me.Edit5.Multiline = True
        Me.Edit5.Name = "Edit5"
        Me.Edit5.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.Edit5.Size = New System.Drawing.Size(365, 63)
        Me.Edit5.TabIndex = 9
        '
        'Edit4
        '
        Me.Edit4.AcceptsReturn = True
        Me.Edit4.AcceptsTab = True
        Me.Edit4.BackColor = System.Drawing.Color.White
        Me.Edit4.Location = New System.Drawing.Point(396, 126)
        Me.Edit4.Multiline = True
        Me.Edit4.Name = "Edit4"
        Me.Edit4.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.Edit4.Size = New System.Drawing.Size(365, 63)
        Me.Edit4.TabIndex = 8
        '
        'Edit3
        '
        Me.Edit3.AcceptsReturn = True
        Me.Edit3.AcceptsTab = True
        Me.Edit3.BackColor = System.Drawing.Color.White
        Me.Edit3.Location = New System.Drawing.Point(10, 126)
        Me.Edit3.Multiline = True
        Me.Edit3.Name = "Edit3"
        Me.Edit3.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.Edit3.Size = New System.Drawing.Size(365, 63)
        Me.Edit3.TabIndex = 7
        '
        'Edit2
        '
        Me.Edit2.AcceptsReturn = True
        Me.Edit2.AcceptsTab = True
        Me.Edit2.BackColor = System.Drawing.Color.White
        Me.Edit2.Location = New System.Drawing.Point(396, 25)
        Me.Edit2.Multiline = True
        Me.Edit2.Name = "Edit2"
        Me.Edit2.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.Edit2.Size = New System.Drawing.Size(365, 63)
        Me.Edit2.TabIndex = 6
        '
        'Edit1
        '
        Me.Edit1.AcceptsReturn = True
        Me.Edit1.AcceptsTab = True
        Me.Edit1.BackColor = System.Drawing.Color.White
        Me.Edit1.Location = New System.Drawing.Point(10, 25)
        Me.Edit1.Multiline = True
        Me.Edit1.Name = "Edit1"
        Me.Edit1.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.Edit1.Size = New System.Drawing.Size(365, 63)
        Me.Edit1.TabIndex = 5
        '
        'Label5
        '
        Me.Label5.AutoSize = True
        Me.Label5.Location = New System.Drawing.Point(7, 206)
        Me.Label5.Name = "Label5"
        Me.Label5.Size = New System.Drawing.Size(60, 13)
        Me.Label5.TabIndex = 4
        Me.Label5.Text = "Evaluation:"
        '
        'Label4
        '
        Me.Label4.AutoSize = True
        Me.Label4.Location = New System.Drawing.Point(393, 110)
        Me.Label4.Name = "Label4"
        Me.Label4.Size = New System.Drawing.Size(95, 13)
        Me.Label4.TabIndex = 3
        Me.Label4.Text = "Nursing Diagnosis:"
        '
        'Label3
        '
        Me.Label3.AutoSize = True
        Me.Label3.Location = New System.Drawing.Point(7, 110)
        Me.Label3.Name = "Label3"
        Me.Label3.Size = New System.Drawing.Size(89, 13)
        Me.Label3.TabIndex = 2
        Me.Label3.Text = "Possible Etiology:"
        '
        'Label2
        '
        Me.Label2.AutoSize = True
        Me.Label2.Location = New System.Drawing.Point(393, 9)
        Me.Label2.Name = "Label2"
        Me.Label2.Size = New System.Drawing.Size(81, 13)
        Me.Label2.TabIndex = 1
        Me.Label2.Text = "Objective Data:"
        '
        'Label1
        '
        Me.Label1.AutoSize = True
        Me.Label1.Location = New System.Drawing.Point(7, 9)
        Me.Label1.Name = "Label1"
        Me.Label1.Size = New System.Drawing.Size(86, 13)
        Me.Label1.TabIndex = 0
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
        Me.TabPage2.Size = New System.Drawing.Size(770, 336)
        Me.TabPage2.TabIndex = 1
        Me.TabPage2.Text = "Conditions and Diseases"
        '
        'GroupBox2
        '
        Me.GroupBox2.Controls.Add(Me.List3)
        Me.GroupBox2.Controls.Add(Me.Label9)
        Me.GroupBox2.Controls.Add(Me.Label7)
        Me.GroupBox2.Location = New System.Drawing.Point(390, 8)
        Me.GroupBox2.Name = "GroupBox2"
        Me.GroupBox2.Size = New System.Drawing.Size(368, 316)
        Me.GroupBox2.TabIndex = 1
        Me.GroupBox2.TabStop = False
        '
        'List3
        '
        Me.List3.FormattingEnabled = True
        Me.List3.Location = New System.Drawing.Point(11, 43)
        Me.List3.Name = "List3"
        Me.List3.Size = New System.Drawing.Size(351, 259)
        Me.List3.TabIndex = 5
        '
        'Label9
        '
        Me.Label9.AutoSize = True
        Me.Label9.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, CType((System.Drawing.FontStyle.Italic Or System.Drawing.FontStyle.Underline), System.Drawing.FontStyle), System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label9.Location = New System.Drawing.Point(8, 27)
        Me.Label9.Name = "Label9"
        Me.Label9.Size = New System.Drawing.Size(106, 13)
        Me.Label9.TabIndex = 4
        Me.Label9.Text = "(Check all that apply)"
        '
        'Label7
        '
        Me.Label7.AutoSize = True
        Me.Label7.Location = New System.Drawing.Point(113, 14)
        Me.Label7.Name = "Label7"
        Me.Label7.Size = New System.Drawing.Size(141, 13)
        Me.Label7.TabIndex = 1
        Me.Label7.Text = "Commonly Related Diseases"
        '
        'GroupBox1
        '
        Me.GroupBox1.Controls.Add(Me.Label8)
        Me.GroupBox1.Controls.Add(Me.List1)
        Me.GroupBox1.Controls.Add(Me.Label6)
        Me.GroupBox1.Location = New System.Drawing.Point(9, 8)
        Me.GroupBox1.Name = "GroupBox1"
        Me.GroupBox1.Size = New System.Drawing.Size(368, 316)
        Me.GroupBox1.TabIndex = 0
        Me.GroupBox1.TabStop = False
        '
        'Label8
        '
        Me.Label8.AutoSize = True
        Me.Label8.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, CType((System.Drawing.FontStyle.Italic Or System.Drawing.FontStyle.Underline), System.Drawing.FontStyle), System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label8.Location = New System.Drawing.Point(8, 27)
        Me.Label8.Name = "Label8"
        Me.Label8.Size = New System.Drawing.Size(106, 13)
        Me.Label8.TabIndex = 3
        Me.Label8.Text = "(Check all that apply)"
        '
        'List1
        '
        Me.List1.FormattingEnabled = True
        Me.List1.Location = New System.Drawing.Point(11, 43)
        Me.List1.Name = "List1"
        Me.List1.Size = New System.Drawing.Size(351, 259)
        Me.List1.TabIndex = 1
        '
        'Label6
        '
        Me.Label6.AutoSize = True
        Me.Label6.Location = New System.Drawing.Point(95, 13)
        Me.Label6.Name = "Label6"
        Me.Label6.Size = New System.Drawing.Size(147, 13)
        Me.Label6.TabIndex = 0
        Me.Label6.Text = "Commonly Related Conditions"
        '
        'TabPage3
        '
        Me.TabPage3.BackColor = System.Drawing.SystemColors.Control
        Me.TabPage3.Controls.Add(Me.Label10)
        Me.TabPage3.Controls.Add(Me.ListBox2)
        Me.TabPage3.Location = New System.Drawing.Point(4, 22)
        Me.TabPage3.Name = "TabPage3"
        Me.TabPage3.Size = New System.Drawing.Size(770, 336)
        Me.TabPage3.TabIndex = 2
        Me.TabPage3.Text = "Planning"
        '
        'Label10
        '
        Me.Label10.AutoSize = True
        Me.Label10.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label10.Location = New System.Drawing.Point(11, 4)
        Me.Label10.Name = "Label10"
        Me.Label10.Size = New System.Drawing.Size(106, 13)
        Me.Label10.TabIndex = 2
        Me.Label10.Text = "(Check all that apply)"
        '
        'ListBox2
        '
        Me.ListBox2.ColumnWidth = 350
        Me.ListBox2.FormattingEnabled = True
        Me.ListBox2.Location = New System.Drawing.Point(11, 19)
        Me.ListBox2.Name = "ListBox2"
        Me.ListBox2.Size = New System.Drawing.Size(746, 289)
        Me.ListBox2.TabIndex = 1
        '
        'TabPage4
        '
        Me.TabPage4.BackColor = System.Drawing.SystemColors.Control
        Me.TabPage4.Controls.Add(Me.Label13)
        Me.TabPage4.Controls.Add(Me.ListBox3)
        Me.TabPage4.Location = New System.Drawing.Point(4, 22)
        Me.TabPage4.Name = "TabPage4"
        Me.TabPage4.Size = New System.Drawing.Size(770, 336)
        Me.TabPage4.TabIndex = 3
        Me.TabPage4.Text = "Interventions"
        '
        'Label13
        '
        Me.Label13.AutoSize = True
        Me.Label13.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label13.Location = New System.Drawing.Point(12, 5)
        Me.Label13.Name = "Label13"
        Me.Label13.Size = New System.Drawing.Size(106, 13)
        Me.Label13.TabIndex = 8
        Me.Label13.Text = "(Check all that apply)"
        '
        'ListBox3
        '
        Me.ListBox3.FormattingEnabled = True
        Me.ListBox3.Location = New System.Drawing.Point(12, 20)
        Me.ListBox3.Name = "ListBox3"
        Me.ListBox3.ScrollAlwaysVisible = True
        Me.ListBox3.Size = New System.Drawing.Size(746, 289)
        Me.ListBox3.TabIndex = 7
        '
        'NurseingCarePlanLib
        '
        Me.AutoScaleBaseSize = New System.Drawing.Size(5, 13)
        Me.ClientSize = New System.Drawing.Size(792, 566)
        Me.Controls.Add(Me.TabControl1)
        Me.Controls.Add(Me.g1Cancel)
        Me.Controls.Add(Me.g1Ok)
        Me.Controls.Add(Me.g1Delete)
        Me.Controls.Add(Me.g1Edit)
        Me.Controls.Add(Me.g1Insert)
        Me.Controls.Add(Me.DataGrid1)
        Me.Icon = CType(resources.GetObject("$this.Icon"), System.Drawing.Icon)
        Me.Name = "NurseingCarePlanLib"
        Me.Text = "Form1"
        Me.Controls.SetChildIndex(Me.btnOK, 0)
        Me.Controls.SetChildIndex(Me.btnCancel, 0)
        Me.Controls.SetChildIndex(Me.btnApply, 0)
        Me.Controls.SetChildIndex(Me.btnSpellChkr, 0)
        Me.Controls.SetChildIndex(Me.DataGrid1, 0)
        Me.Controls.SetChildIndex(Me.g1Insert, 0)
        Me.Controls.SetChildIndex(Me.g1Edit, 0)
        Me.Controls.SetChildIndex(Me.g1Delete, 0)
        Me.Controls.SetChildIndex(Me.g1Ok, 0)
        Me.Controls.SetChildIndex(Me.g1Cancel, 0)
        Me.Controls.SetChildIndex(Me.TabControl1, 0)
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


End Class
