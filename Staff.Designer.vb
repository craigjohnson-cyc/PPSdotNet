<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class Staff
    Inherits PPSmain.gForm


    Public Sub New()
        MyBase.New()

        'This call is required by the Windows Form Designer.
        InitializeComponent()

        'Add any initialization after the InitializeComponent() call
        'cusBehaviorStaff = New cusBehaviorStaff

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

    'Required by the Windows Form Designer
    Private components As System.ComponentModel.IContainer

    'NOTE: The following procedure is required by the Windows Form Designer
    'It can be modified using the Windows Form Designer.  
    'Do not modify it using the code editor.
    Friend WithEvents gDelete As System.Windows.Forms.Button
    Friend WithEvents gEdit As System.Windows.Forms.Button
    Friend WithEvents gInsert As System.Windows.Forms.Button
    'Friend WithEvents FormCancel As System.Windows.Forms.Button
    'Friend WithEvents FormOK As System.Windows.Forms.Button
    'Friend WithEvents FormApply As System.Windows.Forms.Button
    Friend WithEvents Check1 As System.Windows.Forms.CheckBox
    Friend WithEvents Label1 As System.Windows.Forms.Label
    Friend WithEvents TabControl1 As System.Windows.Forms.TabControl
    Friend WithEvents Demographics As System.Windows.Forms.TabPage
    Friend WithEvents privileges As System.Windows.Forms.TabPage
    Friend WithEvents GroupBox1 As System.Windows.Forms.GroupBox
    Friend WithEvents GroupBox2 As System.Windows.Forms.GroupBox
    Friend WithEvents Label2 As System.Windows.Forms.Label
    Friend WithEvents Text1 As HTextBox
    Friend WithEvents Text2 As HTextBox
    Friend WithEvents Text3 As HTextBox
    Friend WithEvents Text4 As HTextBox
    Friend WithEvents Text5 As HTextBox
    Friend WithEvents Combo1 As System.Windows.Forms.ComboBox
    Friend WithEvents Text6 As HTextBox
    Friend WithEvents Label3 As System.Windows.Forms.Label
    Friend WithEvents Label4 As System.Windows.Forms.Label
    Friend WithEvents Label5 As System.Windows.Forms.Label
    Friend WithEvents Label6 As System.Windows.Forms.Label
    Friend WithEvents Label7 As System.Windows.Forms.Label
    Friend WithEvents Label8 As System.Windows.Forms.Label
    Friend WithEvents Label9 As System.Windows.Forms.Label
    Friend WithEvents Label10 As System.Windows.Forms.Label
    Friend WithEvents Text7 As HTextBox
    Friend WithEvents Label11 As System.Windows.Forms.Label
    Friend WithEvents Text8 As HTextBox
    Friend WithEvents ComboBox1 As System.Windows.Forms.ComboBox
    Friend WithEvents ComboBox2 As System.Windows.Forms.ComboBox
    Friend WithEvents DateTimePicker1 As System.Windows.Forms.DateTimePicker
    Friend WithEvents Label12 As System.Windows.Forms.Label
    Friend WithEvents DateTimePicker2 As System.Windows.Forms.DateTimePicker
    Friend WithEvents NumericUpDown1 As System.Windows.Forms.NumericUpDown
    Friend WithEvents Label13 As System.Windows.Forms.Label
    Friend WithEvents Text11 As HTextBox
    Friend WithEvents Text14 As HTextBox
    Friend WithEvents Text15 As HTextBox
    Friend WithEvents Text16 As HTextBox
    Friend WithEvents Label14 As System.Windows.Forms.Label
    Friend WithEvents ComboBox3 As System.Windows.Forms.ComboBox
    Friend WithEvents Edit1 As HTextBox
    Friend WithEvents Button1 As System.Windows.Forms.Button
    Friend WithEvents Check2 As System.Windows.Forms.CheckBox
    Friend WithEvents StaffGrid As System.Windows.Forms.DataGrid
    Friend WithEvents gOptions As System.Windows.Forms.Button
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()
        Dim resources As System.ComponentModel.ComponentResourceManager = New System.ComponentModel.ComponentResourceManager(GetType(Staff))
        Me.StaffGrid = New System.Windows.Forms.DataGrid
        Me.gDelete = New System.Windows.Forms.Button
        Me.gEdit = New System.Windows.Forms.Button
        Me.gInsert = New System.Windows.Forms.Button
        Me.Check1 = New System.Windows.Forms.CheckBox
        Me.Label1 = New System.Windows.Forms.Label
        Me.TabControl1 = New System.Windows.Forms.TabControl
        Me.Demographics = New System.Windows.Forms.TabPage
        Me.GroupBox1 = New System.Windows.Forms.GroupBox
        Me.Button1 = New System.Windows.Forms.Button
        Me.Edit1 = New PPSmain.HTextBox
        Me.ComboBox3 = New System.Windows.Forms.ComboBox
        Me.Label14 = New System.Windows.Forms.Label
        Me.Text16 = New PPSmain.HTextBox
        Me.Text15 = New PPSmain.HTextBox
        Me.Text14 = New PPSmain.HTextBox
        Me.Check2 = New System.Windows.Forms.CheckBox
        Me.Text11 = New PPSmain.HTextBox
        Me.Label13 = New System.Windows.Forms.Label
        Me.NumericUpDown1 = New System.Windows.Forms.NumericUpDown
        Me.DateTimePicker2 = New System.Windows.Forms.DateTimePicker
        Me.Label12 = New System.Windows.Forms.Label
        Me.DateTimePicker1 = New System.Windows.Forms.DateTimePicker
        Me.ComboBox2 = New System.Windows.Forms.ComboBox
        Me.ComboBox1 = New System.Windows.Forms.ComboBox
        Me.Text8 = New PPSmain.HTextBox
        Me.Label11 = New System.Windows.Forms.Label
        Me.Text7 = New PPSmain.HTextBox
        Me.Label10 = New System.Windows.Forms.Label
        Me.Label9 = New System.Windows.Forms.Label
        Me.Label8 = New System.Windows.Forms.Label
        Me.Label7 = New System.Windows.Forms.Label
        Me.Label6 = New System.Windows.Forms.Label
        Me.Label5 = New System.Windows.Forms.Label
        Me.Label4 = New System.Windows.Forms.Label
        Me.Label3 = New System.Windows.Forms.Label
        Me.Text6 = New PPSmain.HTextBox
        Me.Combo1 = New System.Windows.Forms.ComboBox
        Me.Text5 = New PPSmain.HTextBox
        Me.Text4 = New PPSmain.HTextBox
        Me.Text3 = New PPSmain.HTextBox
        Me.Text2 = New PPSmain.HTextBox
        Me.Text1 = New PPSmain.HTextBox
        Me.Label2 = New System.Windows.Forms.Label
        Me.privileges = New System.Windows.Forms.TabPage
        Me.GroupBox2 = New System.Windows.Forms.GroupBox
        Me.p2Check18 = New System.Windows.Forms.CheckBox
        Me.p2Check17 = New System.Windows.Forms.CheckBox
        Me.p2Check16 = New System.Windows.Forms.CheckBox
        Me.p2Check15 = New System.Windows.Forms.CheckBox
        Me.p2Check14 = New System.Windows.Forms.CheckBox
        Me.p2Check13 = New System.Windows.Forms.CheckBox
        Me.p2Check12 = New System.Windows.Forms.CheckBox
        Me.p2Check11 = New System.Windows.Forms.CheckBox
        Me.p2Text1 = New System.Windows.Forms.TextBox
        Me.p2Combo3 = New System.Windows.Forms.ComboBox
        Me.p2Combo2 = New System.Windows.Forms.ComboBox
        Me.p2Combo1 = New System.Windows.Forms.ComboBox
        Me.p2Check10 = New System.Windows.Forms.CheckBox
        Me.p2Check9 = New System.Windows.Forms.CheckBox
        Me.p2Check8 = New System.Windows.Forms.CheckBox
        Me.p2Check7 = New System.Windows.Forms.CheckBox
        Me.p2Check6 = New System.Windows.Forms.CheckBox
        Me.p2Check5 = New System.Windows.Forms.CheckBox
        Me.p2Check4 = New System.Windows.Forms.CheckBox
        Me.p2Check3 = New System.Windows.Forms.CheckBox
        Me.p2Check2 = New System.Windows.Forms.CheckBox
        Me.p2Check1 = New System.Windows.Forms.CheckBox
        Me.p2Text2 = New System.Windows.Forms.TextBox
        Me.g2_Custom = New System.Windows.Forms.Button
        Me.g2_Options = New System.Windows.Forms.Button
        Me.g2_Cancel = New System.Windows.Forms.Button
        Me.g2_OK = New System.Windows.Forms.Button
        Me.g2_Delete = New System.Windows.Forms.Button
        Me.g2_Edit = New System.Windows.Forms.Button
        Me.g2_Insert = New System.Windows.Forms.Button
        Me.DataGrid2 = New System.Windows.Forms.DataGrid
        Me.gOptions = New System.Windows.Forms.Button
        CType(Me.StaffGrid, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.TabControl1.SuspendLayout()
        Me.Demographics.SuspendLayout()
        Me.GroupBox1.SuspendLayout()
        CType(Me.NumericUpDown1, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.privileges.SuspendLayout()
        Me.GroupBox2.SuspendLayout()
        CType(Me.DataGrid2, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.SuspendLayout()
        '
        'StaffGrid
        '
        Me.StaffGrid.BackgroundColor = System.Drawing.SystemColors.Control
        Me.StaffGrid.DataMember = ""
        Me.StaffGrid.HeaderForeColor = System.Drawing.SystemColors.ControlText
        Me.StaffGrid.Location = New System.Drawing.Point(8, 32)
        Me.StaffGrid.Name = "StaffGrid"
        Me.StaffGrid.Size = New System.Drawing.Size(344, 424)
        Me.StaffGrid.TabIndex = 0
        '
        'gDelete
        '
        Me.gDelete.Location = New System.Drawing.Point(182, 456)
        Me.gDelete.Name = "gDelete"
        Me.gDelete.Size = New System.Drawing.Size(86, 24)
        Me.gDelete.TabIndex = 14
        Me.gDelete.Text = "Delete"
        '
        'gEdit
        '
        Me.gEdit.Location = New System.Drawing.Point(95, 456)
        Me.gEdit.Name = "gEdit"
        Me.gEdit.Size = New System.Drawing.Size(86, 24)
        Me.gEdit.TabIndex = 13
        Me.gEdit.Text = "Edit"
        '
        'gInsert
        '
        Me.gInsert.Location = New System.Drawing.Point(8, 456)
        Me.gInsert.Name = "gInsert"
        Me.gInsert.Size = New System.Drawing.Size(86, 24)
        Me.gInsert.TabIndex = 12
        Me.gInsert.Text = "Insert"
        '
        'Check1
        '
        Me.Check1.Location = New System.Drawing.Point(12, 512)
        Me.Check1.Name = "Check1"
        Me.Check1.Size = New System.Drawing.Size(360, 16)
        Me.Check1.TabIndex = 20
        Me.Check1.Text = "Include previously deleted staff?"
        '
        'Label1
        '
        Me.Label1.Location = New System.Drawing.Point(12, 488)
        Me.Label1.Name = "Label1"
        Me.Label1.Size = New System.Drawing.Size(768, 16)
        Me.Label1.TabIndex = 19
        Me.Label1.Text = "When ""Include previously deleted staff?"" is checked, previously deleted staff wil" & _
            "l be marked with a red X."
        '
        'TabControl1
        '
        Me.TabControl1.Controls.Add(Me.Demographics)
        Me.TabControl1.Controls.Add(Me.privileges)
        Me.TabControl1.Location = New System.Drawing.Point(0, 8)
        Me.TabControl1.Name = "TabControl1"
        Me.TabControl1.SelectedIndex = 0
        Me.TabControl1.Size = New System.Drawing.Size(792, 528)
        Me.TabControl1.TabIndex = 21
        '
        'Demographics
        '
        Me.Demographics.Controls.Add(Me.GroupBox1)
        Me.Demographics.Location = New System.Drawing.Point(4, 22)
        Me.Demographics.Name = "Demographics"
        Me.Demographics.Size = New System.Drawing.Size(784, 502)
        Me.Demographics.TabIndex = 1
        Me.Demographics.Text = "Demographics"
        '
        'GroupBox1
        '
        Me.GroupBox1.Controls.Add(Me.Button1)
        Me.GroupBox1.Controls.Add(Me.Edit1)
        Me.GroupBox1.Controls.Add(Me.ComboBox3)
        Me.GroupBox1.Controls.Add(Me.Label14)
        Me.GroupBox1.Controls.Add(Me.Text16)
        Me.GroupBox1.Controls.Add(Me.Text15)
        Me.GroupBox1.Controls.Add(Me.Text14)
        Me.GroupBox1.Controls.Add(Me.Check2)
        Me.GroupBox1.Controls.Add(Me.Text11)
        Me.GroupBox1.Controls.Add(Me.Label13)
        Me.GroupBox1.Controls.Add(Me.NumericUpDown1)
        Me.GroupBox1.Controls.Add(Me.DateTimePicker2)
        Me.GroupBox1.Controls.Add(Me.Label12)
        Me.GroupBox1.Controls.Add(Me.DateTimePicker1)
        Me.GroupBox1.Controls.Add(Me.ComboBox2)
        Me.GroupBox1.Controls.Add(Me.ComboBox1)
        Me.GroupBox1.Controls.Add(Me.Text8)
        Me.GroupBox1.Controls.Add(Me.Label11)
        Me.GroupBox1.Controls.Add(Me.Text7)
        Me.GroupBox1.Controls.Add(Me.Label10)
        Me.GroupBox1.Controls.Add(Me.Label9)
        Me.GroupBox1.Controls.Add(Me.Label8)
        Me.GroupBox1.Controls.Add(Me.Label7)
        Me.GroupBox1.Controls.Add(Me.Label6)
        Me.GroupBox1.Controls.Add(Me.Label5)
        Me.GroupBox1.Controls.Add(Me.Label4)
        Me.GroupBox1.Controls.Add(Me.Label3)
        Me.GroupBox1.Controls.Add(Me.Text6)
        Me.GroupBox1.Controls.Add(Me.Combo1)
        Me.GroupBox1.Controls.Add(Me.Text5)
        Me.GroupBox1.Controls.Add(Me.Text4)
        Me.GroupBox1.Controls.Add(Me.Text3)
        Me.GroupBox1.Controls.Add(Me.Text2)
        Me.GroupBox1.Controls.Add(Me.Text1)
        Me.GroupBox1.Controls.Add(Me.Label2)
        Me.GroupBox1.Location = New System.Drawing.Point(352, 0)
        Me.GroupBox1.Name = "GroupBox1"
        Me.GroupBox1.Size = New System.Drawing.Size(424, 448)
        Me.GroupBox1.TabIndex = 0
        Me.GroupBox1.TabStop = False
        '
        'Button1
        '
        Me.Button1.Font = New System.Drawing.Font("Microsoft Sans Serif", 14.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Button1.Location = New System.Drawing.Point(384, 328)
        Me.Button1.Name = "Button1"
        Me.Button1.Size = New System.Drawing.Size(24, 24)
        Me.Button1.TabIndex = 34
        Me.Button1.Text = "+"
        '
        'Edit1
        '
        Me.Edit1.AcceptsReturn = True
        Me.Edit1.AcceptsTab = True
        Me.Edit1.Location = New System.Drawing.Point(256, 360)
        Me.Edit1.Multiline = True
        Me.Edit1.Name = "Edit1"
        Me.Edit1.Size = New System.Drawing.Size(160, 80)
        Me.Edit1.TabIndex = 33
        Me.Edit1.Text = "Edit1"
        '
        'ComboBox3
        '
        Me.ComboBox3.FormattingEnabled = True
        Me.ComboBox3.Location = New System.Drawing.Point(256, 328)
        Me.ComboBox3.Name = "ComboBox3"
        Me.ComboBox3.Size = New System.Drawing.Size(120, 21)
        Me.ComboBox3.TabIndex = 32
        Me.ComboBox3.Text = "ComboBox3"
        '
        'Label14
        '
        Me.Label14.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label14.Location = New System.Drawing.Point(256, 304)
        Me.Label14.Name = "Label14"
        Me.Label14.Size = New System.Drawing.Size(152, 24)
        Me.Label14.TabIndex = 31
        Me.Label14.Text = "Security Roles:"
        Me.Label14.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Text16
        '
        Me.Text16.Location = New System.Drawing.Point(104, 421)
        Me.Text16.Name = "Text16"
        Me.Text16.PasswordChar = Global.Microsoft.VisualBasic.ChrW(42)
        Me.Text16.Size = New System.Drawing.Size(144, 20)
        Me.Text16.TabIndex = 30
        Me.Text16.Text = "Text16"
        '
        'Text15
        '
        Me.Text15.Location = New System.Drawing.Point(104, 397)
        Me.Text15.Name = "Text15"
        Me.Text15.PasswordChar = Global.Microsoft.VisualBasic.ChrW(42)
        Me.Text15.Size = New System.Drawing.Size(144, 20)
        Me.Text15.TabIndex = 29
        Me.Text15.Text = "Text15"
        '
        'Text14
        '
        Me.Text14.Location = New System.Drawing.Point(104, 374)
        Me.Text14.Name = "Text14"
        Me.Text14.Size = New System.Drawing.Size(144, 20)
        Me.Text14.TabIndex = 28
        Me.Text14.Text = "Text14"
        '
        'Check2
        '
        Me.Check2.AutoSize = True
        Me.Check2.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft
        Me.Check2.Location = New System.Drawing.Point(183, 259)
        Me.Check2.Name = "Check2"
        Me.Check2.RightToLeft = System.Windows.Forms.RightToLeft.No
        Me.Check2.Size = New System.Drawing.Size(90, 17)
        Me.Check2.TabIndex = 27
        Me.Check2.Text = "Signed Policy"
        '
        'Text11
        '
        Me.Text11.Location = New System.Drawing.Point(104, 257)
        Me.Text11.Name = "Text11"
        Me.Text11.Size = New System.Drawing.Size(72, 20)
        Me.Text11.TabIndex = 26
        Me.Text11.Text = "Text11"
        '
        'Label13
        '
        Me.Label13.AutoSize = True
        Me.Label13.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label13.Location = New System.Drawing.Point(8, 261)
        Me.Label13.Name = "Label13"
        Me.Label13.Size = New System.Drawing.Size(56, 13)
        Me.Label13.TabIndex = 25
        Me.Label13.Text = "Cost/Hour"
        Me.Label13.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'NumericUpDown1
        '
        Me.NumericUpDown1.Location = New System.Drawing.Point(104, 352)
        Me.NumericUpDown1.Maximum = New Decimal(New Integer() {5, 0, 0, 0})
        Me.NumericUpDown1.Name = "NumericUpDown1"
        Me.NumericUpDown1.Size = New System.Drawing.Size(56, 20)
        Me.NumericUpDown1.TabIndex = 24
        '
        'DateTimePicker2
        '
        Me.DateTimePicker2.Format = System.Windows.Forms.DateTimePickerFormat.[Short]
        Me.DateTimePicker2.Location = New System.Drawing.Point(312, 232)
        Me.DateTimePicker2.Name = "DateTimePicker2"
        Me.DateTimePicker2.Size = New System.Drawing.Size(104, 20)
        Me.DateTimePicker2.TabIndex = 23
        '
        'Label12
        '
        Me.Label12.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label12.Location = New System.Drawing.Point(224, 232)
        Me.Label12.Name = "Label12"
        Me.Label12.Size = New System.Drawing.Size(80, 24)
        Me.Label12.TabIndex = 22
        Me.Label12.Text = "Started"
        Me.Label12.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'DateTimePicker1
        '
        Me.DateTimePicker1.Format = System.Windows.Forms.DateTimePickerFormat.[Short]
        Me.DateTimePicker1.Location = New System.Drawing.Point(104, 232)
        Me.DateTimePicker1.Name = "DateTimePicker1"
        Me.DateTimePicker1.Size = New System.Drawing.Size(104, 20)
        Me.DateTimePicker1.TabIndex = 21
        '
        'ComboBox2
        '
        Me.ComboBox2.FormattingEnabled = True
        Me.ComboBox2.Location = New System.Drawing.Point(104, 200)
        Me.ComboBox2.Name = "ComboBox2"
        Me.ComboBox2.Size = New System.Drawing.Size(248, 21)
        Me.ComboBox2.TabIndex = 20
        Me.ComboBox2.Text = "ComboBox2"
        '
        'ComboBox1
        '
        Me.ComboBox1.FormattingEnabled = True
        Me.ComboBox1.Location = New System.Drawing.Point(104, 168)
        Me.ComboBox1.Name = "ComboBox1"
        Me.ComboBox1.Size = New System.Drawing.Size(248, 21)
        Me.ComboBox1.TabIndex = 19
        Me.ComboBox1.Text = "ComboBox1"
        '
        'Text8
        '
        Me.Text8.Location = New System.Drawing.Point(352, 136)
        Me.Text8.Name = "Text8"
        Me.Text8.Size = New System.Drawing.Size(56, 20)
        Me.Text8.TabIndex = 18
        Me.Text8.Text = "Text8"
        '
        'Label11
        '
        Me.Label11.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label11.Location = New System.Drawing.Point(264, 136)
        Me.Label11.Name = "Label11"
        Me.Label11.Size = New System.Drawing.Size(81, 24)
        Me.Label11.TabIndex = 17
        Me.Label11.Text = "Staff ID"
        Me.Label11.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Text7
        '
        Me.Text7.Location = New System.Drawing.Point(104, 136)
        Me.Text7.Name = "Text7"
        Me.Text7.Size = New System.Drawing.Size(152, 20)
        Me.Text7.TabIndex = 16
        Me.Text7.Text = "Text7"
        '
        'Label10
        '
        Me.Label10.AutoSize = True
        Me.Label10.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label10.Location = New System.Drawing.Point(8, 425)
        Me.Label10.Name = "Label10"
        Me.Label10.Size = New System.Drawing.Size(91, 13)
        Me.Label10.TabIndex = 15
        Me.Label10.Text = "Repeat Password"
        Me.Label10.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label9
        '
        Me.Label9.AutoSize = True
        Me.Label9.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label9.Location = New System.Drawing.Point(8, 401)
        Me.Label9.Name = "Label9"
        Me.Label9.Size = New System.Drawing.Size(53, 13)
        Me.Label9.TabIndex = 14
        Me.Label9.Text = "Password"
        Me.Label9.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label8
        '
        Me.Label8.AutoSize = True
        Me.Label8.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label8.Location = New System.Drawing.Point(8, 378)
        Me.Label8.Name = "Label8"
        Me.Label8.Size = New System.Drawing.Size(79, 13)
        Me.Label8.TabIndex = 13
        Me.Label8.Text = "SQL Username"
        Me.Label8.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label7
        '
        Me.Label7.AutoSize = True
        Me.Label7.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label7.Location = New System.Drawing.Point(8, 356)
        Me.Label7.Name = "Label7"
        Me.Label7.Size = New System.Drawing.Size(74, 13)
        Me.Label7.TabIndex = 12
        Me.Label7.Text = "Security Level"
        Me.Label7.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label6
        '
        Me.Label6.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label6.Location = New System.Drawing.Point(8, 232)
        Me.Label6.Name = "Label6"
        Me.Label6.Size = New System.Drawing.Size(95, 24)
        Me.Label6.TabIndex = 11
        Me.Label6.Text = "Birthday"
        Me.Label6.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label5
        '
        Me.Label5.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label5.Location = New System.Drawing.Point(8, 200)
        Me.Label5.Name = "Label5"
        Me.Label5.Size = New System.Drawing.Size(95, 24)
        Me.Label5.TabIndex = 10
        Me.Label5.Text = "Location"
        Me.Label5.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label4
        '
        Me.Label4.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label4.Location = New System.Drawing.Point(8, 168)
        Me.Label4.Name = "Label4"
        Me.Label4.Size = New System.Drawing.Size(95, 24)
        Me.Label4.TabIndex = 9
        Me.Label4.Text = "Position"
        Me.Label4.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label3
        '
        Me.Label3.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label3.Location = New System.Drawing.Point(8, 136)
        Me.Label3.Name = "Label3"
        Me.Label3.Size = New System.Drawing.Size(95, 24)
        Me.Label3.TabIndex = 8
        Me.Label3.Text = "Phone #"
        Me.Label3.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Text6
        '
        Me.Text6.Location = New System.Drawing.Point(304, 104)
        Me.Text6.Name = "Text6"
        Me.Text6.Size = New System.Drawing.Size(80, 20)
        Me.Text6.TabIndex = 7
        Me.Text6.Text = "Text6"
        '
        'Combo1
        '
        Me.Combo1.FormattingEnabled = True
        Me.Combo1.Location = New System.Drawing.Point(184, 104)
        Me.Combo1.Name = "Combo1"
        Me.Combo1.Size = New System.Drawing.Size(112, 21)
        Me.Combo1.TabIndex = 6
        Me.Combo1.Text = "Combo1"
        '
        'Text5
        '
        Me.Text5.Location = New System.Drawing.Point(8, 104)
        Me.Text5.Name = "Text5"
        Me.Text5.Size = New System.Drawing.Size(160, 20)
        Me.Text5.TabIndex = 5
        Me.Text5.Text = "Text5"
        '
        'Text4
        '
        Me.Text4.Location = New System.Drawing.Point(8, 72)
        Me.Text4.Name = "Text4"
        Me.Text4.Size = New System.Drawing.Size(376, 20)
        Me.Text4.TabIndex = 4
        Me.Text4.Text = "Text4"
        '
        'Text3
        '
        Me.Text3.Location = New System.Drawing.Point(264, 40)
        Me.Text3.Name = "Text3"
        Me.Text3.Size = New System.Drawing.Size(120, 20)
        Me.Text3.TabIndex = 3
        Me.Text3.Text = "Text3"
        '
        'Text2
        '
        Me.Text2.Location = New System.Drawing.Point(136, 40)
        Me.Text2.Name = "Text2"
        Me.Text2.Size = New System.Drawing.Size(120, 20)
        Me.Text2.TabIndex = 2
        Me.Text2.Text = "Text2"
        '
        'Text1
        '
        Me.Text1.Location = New System.Drawing.Point(8, 40)
        Me.Text1.Name = "Text1"
        Me.Text1.Size = New System.Drawing.Size(120, 20)
        Me.Text1.TabIndex = 1
        Me.Text1.Text = "Text1"
        '
        'Label2
        '
        Me.Label2.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label2.Location = New System.Drawing.Point(8, 16)
        Me.Label2.Name = "Label2"
        Me.Label2.Size = New System.Drawing.Size(312, 24)
        Me.Label2.TabIndex = 0
        Me.Label2.Text = "Name (First, Middle, Last) and Address"
        '
        'privileges
        '
        Me.privileges.Controls.Add(Me.GroupBox2)
        Me.privileges.Location = New System.Drawing.Point(4, 22)
        Me.privileges.Name = "privileges"
        Me.privileges.Size = New System.Drawing.Size(784, 502)
        Me.privileges.TabIndex = 0
        Me.privileges.Text = "Folder viewing privileges"
        '
        'GroupBox2
        '
        Me.GroupBox2.Controls.Add(Me.p2Check18)
        Me.GroupBox2.Controls.Add(Me.p2Check17)
        Me.GroupBox2.Controls.Add(Me.p2Check16)
        Me.GroupBox2.Controls.Add(Me.p2Check15)
        Me.GroupBox2.Controls.Add(Me.p2Check14)
        Me.GroupBox2.Controls.Add(Me.p2Check13)
        Me.GroupBox2.Controls.Add(Me.p2Check12)
        Me.GroupBox2.Controls.Add(Me.p2Check11)
        Me.GroupBox2.Controls.Add(Me.p2Text1)
        Me.GroupBox2.Controls.Add(Me.p2Combo3)
        Me.GroupBox2.Controls.Add(Me.p2Combo2)
        Me.GroupBox2.Controls.Add(Me.p2Combo1)
        Me.GroupBox2.Controls.Add(Me.p2Check10)
        Me.GroupBox2.Controls.Add(Me.p2Check9)
        Me.GroupBox2.Controls.Add(Me.p2Check8)
        Me.GroupBox2.Controls.Add(Me.p2Check7)
        Me.GroupBox2.Controls.Add(Me.p2Check6)
        Me.GroupBox2.Controls.Add(Me.p2Check5)
        Me.GroupBox2.Controls.Add(Me.p2Check4)
        Me.GroupBox2.Controls.Add(Me.p2Check3)
        Me.GroupBox2.Controls.Add(Me.p2Check2)
        Me.GroupBox2.Controls.Add(Me.p2Check1)
        Me.GroupBox2.Controls.Add(Me.p2Text2)
        Me.GroupBox2.Controls.Add(Me.g2_Custom)
        Me.GroupBox2.Controls.Add(Me.g2_Options)
        Me.GroupBox2.Controls.Add(Me.g2_Cancel)
        Me.GroupBox2.Controls.Add(Me.g2_OK)
        Me.GroupBox2.Controls.Add(Me.g2_Delete)
        Me.GroupBox2.Controls.Add(Me.g2_Edit)
        Me.GroupBox2.Controls.Add(Me.g2_Insert)
        Me.GroupBox2.Controls.Add(Me.DataGrid2)
        Me.GroupBox2.Location = New System.Drawing.Point(352, 0)
        Me.GroupBox2.Name = "GroupBox2"
        Me.GroupBox2.Size = New System.Drawing.Size(424, 448)
        Me.GroupBox2.TabIndex = 0
        Me.GroupBox2.TabStop = False
        '
        'p2Check18
        '
        Me.p2Check18.AutoSize = True
        Me.p2Check18.Checked = True
        Me.p2Check18.CheckState = System.Windows.Forms.CheckState.Checked
        Me.p2Check18.Location = New System.Drawing.Point(234, 381)
        Me.p2Check18.Name = "p2Check18"
        Me.p2Check18.Size = New System.Drawing.Size(120, 17)
        Me.p2Check18.TabIndex = 53
        Me.p2Check18.Text = "Vision for the Future"
        Me.p2Check18.UseVisualStyleBackColor = True
        '
        'p2Check17
        '
        Me.p2Check17.AutoSize = True
        Me.p2Check17.Checked = True
        Me.p2Check17.CheckState = System.Windows.Forms.CheckState.Checked
        Me.p2Check17.Location = New System.Drawing.Point(120, 381)
        Me.p2Check17.Name = "p2Check17"
        Me.p2Check17.Size = New System.Drawing.Size(108, 17)
        Me.p2Check17.TabIndex = 52
        Me.p2Check17.Text = "Income/Financial"
        Me.p2Check17.UseVisualStyleBackColor = True
        '
        'p2Check16
        '
        Me.p2Check16.AutoSize = True
        Me.p2Check16.Checked = True
        Me.p2Check16.CheckState = System.Windows.Forms.CheckState.Checked
        Me.p2Check16.Location = New System.Drawing.Point(7, 381)
        Me.p2Check16.Name = "p2Check16"
        Me.p2Check16.Size = New System.Drawing.Size(107, 17)
        Me.p2Check16.TabIndex = 51
        Me.p2Check16.Text = "Accounts/Assets"
        Me.p2Check16.UseVisualStyleBackColor = True
        '
        'p2Check15
        '
        Me.p2Check15.AutoSize = True
        Me.p2Check15.Checked = True
        Me.p2Check15.CheckState = System.Windows.Forms.CheckState.Checked
        Me.p2Check15.Location = New System.Drawing.Point(264, 363)
        Me.p2Check15.Name = "p2Check15"
        Me.p2Check15.Size = New System.Drawing.Size(84, 17)
        Me.p2Check15.TabIndex = 50
        Me.p2Check15.Text = "Social Work"
        Me.p2Check15.UseVisualStyleBackColor = True
        '
        'p2Check14
        '
        Me.p2Check14.AutoSize = True
        Me.p2Check14.Checked = True
        Me.p2Check14.CheckState = System.Windows.Forms.CheckState.Checked
        Me.p2Check14.Location = New System.Drawing.Point(208, 363)
        Me.p2Check14.Name = "p2Check14"
        Me.p2Check14.Size = New System.Drawing.Size(50, 17)
        Me.p2Check14.TabIndex = 49
        Me.p2Check14.Text = "Skills"
        Me.p2Check14.UseVisualStyleBackColor = True
        '
        'p2Check13
        '
        Me.p2Check13.AutoSize = True
        Me.p2Check13.Checked = True
        Me.p2Check13.CheckState = System.Windows.Forms.CheckState.Checked
        Me.p2Check13.Location = New System.Drawing.Point(141, 363)
        Me.p2Check13.Name = "p2Check13"
        Me.p2Check13.Size = New System.Drawing.Size(68, 17)
        Me.p2Check13.TabIndex = 48
        Me.p2Check13.Text = "Behavior"
        Me.p2Check13.UseVisualStyleBackColor = True
        '
        'p2Check12
        '
        Me.p2Check12.AutoSize = True
        Me.p2Check12.Checked = True
        Me.p2Check12.CheckState = System.Windows.Forms.CheckState.Checked
        Me.p2Check12.Location = New System.Drawing.Point(78, 363)
        Me.p2Check12.Name = "p2Check12"
        Me.p2Check12.Size = New System.Drawing.Size(57, 17)
        Me.p2Check12.TabIndex = 47
        Me.p2Check12.Text = "Health"
        Me.p2Check12.UseVisualStyleBackColor = True
        '
        'p2Check11
        '
        Me.p2Check11.AutoSize = True
        Me.p2Check11.Checked = True
        Me.p2Check11.CheckState = System.Windows.Forms.CheckState.Checked
        Me.p2Check11.Location = New System.Drawing.Point(7, 363)
        Me.p2Check11.Name = "p2Check11"
        Me.p2Check11.Size = New System.Drawing.Size(65, 17)
        Me.p2Check11.TabIndex = 46
        Me.p2Check11.Text = "Key Info"
        Me.p2Check11.UseVisualStyleBackColor = True
        '
        'p2Text1
        '
        Me.p2Text1.BackColor = System.Drawing.SystemColors.Window
        Me.p2Text1.Location = New System.Drawing.Point(226, 187)
        Me.p2Text1.Name = "p2Text1"
        Me.p2Text1.Size = New System.Drawing.Size(192, 20)
        Me.p2Text1.TabIndex = 45
        '
        'p2Combo3
        '
        Me.p2Combo3.FormattingEnabled = True
        Me.p2Combo3.Location = New System.Drawing.Point(226, 164)
        Me.p2Combo3.Name = "p2Combo3"
        Me.p2Combo3.Size = New System.Drawing.Size(192, 21)
        Me.p2Combo3.TabIndex = 44
        '
        'p2Combo2
        '
        Me.p2Combo2.FormattingEnabled = True
        Me.p2Combo2.Location = New System.Drawing.Point(226, 141)
        Me.p2Combo2.Name = "p2Combo2"
        Me.p2Combo2.Size = New System.Drawing.Size(192, 21)
        Me.p2Combo2.TabIndex = 43
        '
        'p2Combo1
        '
        Me.p2Combo1.FormattingEnabled = True
        Me.p2Combo1.Location = New System.Drawing.Point(226, 118)
        Me.p2Combo1.Name = "p2Combo1"
        Me.p2Combo1.Size = New System.Drawing.Size(192, 21)
        Me.p2Combo1.TabIndex = 42
        '
        'p2Check10
        '
        Me.p2Check10.AutoSize = True
        Me.p2Check10.Location = New System.Drawing.Point(7, 189)
        Me.p2Check10.Name = "p2Check10"
        Me.p2Check10.Size = New System.Drawing.Size(111, 17)
        Me.p2Check10.TabIndex = 41
        Me.p2Check10.Text = "Specify Condition:"
        Me.p2Check10.UseVisualStyleBackColor = True
        '
        'p2Check9
        '
        Me.p2Check9.AutoSize = True
        Me.p2Check9.Location = New System.Drawing.Point(7, 166)
        Me.p2Check9.Name = "p2Check9"
        Me.p2Check9.Size = New System.Drawing.Size(100, 17)
        Me.p2Check9.TabIndex = 40
        Me.p2Check9.Text = "Day Program is:"
        Me.p2Check9.UseVisualStyleBackColor = True
        '
        'p2Check8
        '
        Me.p2Check8.AutoSize = True
        Me.p2Check8.Location = New System.Drawing.Point(7, 143)
        Me.p2Check8.Name = "p2Check8"
        Me.p2Check8.Size = New System.Drawing.Size(80, 17)
        Me.p2Check8.TabIndex = 39
        Me.p2Check8.Text = "Location is:"
        Me.p2Check8.UseVisualStyleBackColor = True
        '
        'p2Check7
        '
        Me.p2Check7.AutoSize = True
        Me.p2Check7.Location = New System.Drawing.Point(7, 120)
        Me.p2Check7.Name = "p2Check7"
        Me.p2Check7.Size = New System.Drawing.Size(75, 17)
        Me.p2Check7.TabIndex = 38
        Me.p2Check7.Text = "p2Check7"
        Me.p2Check7.UseVisualStyleBackColor = True
        '
        'p2Check6
        '
        Me.p2Check6.AutoSize = True
        Me.p2Check6.Location = New System.Drawing.Point(7, 103)
        Me.p2Check6.Name = "p2Check6"
        Me.p2Check6.Size = New System.Drawing.Size(210, 17)
        Me.p2Check6.TabIndex = 37
        Me.p2Check6.Text = "He/She has at least one schedule item"
        Me.p2Check6.UseVisualStyleBackColor = True
        '
        'p2Check5
        '
        Me.p2Check5.AutoSize = True
        Me.p2Check5.Location = New System.Drawing.Point(7, 87)
        Me.p2Check5.Name = "p2Check5"
        Me.p2Check5.Size = New System.Drawing.Size(224, 17)
        Me.p2Check5.TabIndex = 36
        Me.p2Check5.Text = "He/She has at least one Staff Assignment"
        Me.p2Check5.UseVisualStyleBackColor = True
        '
        'p2Check4
        '
        Me.p2Check4.AutoSize = True
        Me.p2Check4.Location = New System.Drawing.Point(7, 71)
        Me.p2Check4.Name = "p2Check4"
        Me.p2Check4.Size = New System.Drawing.Size(225, 17)
        Me.p2Check4.TabIndex = 35
        Me.p2Check4.Text = "He/She has at least one service objective"
        Me.p2Check4.UseVisualStyleBackColor = True
        '
        'p2Check3
        '
        Me.p2Check3.AutoSize = True
        Me.p2Check3.Location = New System.Drawing.Point(7, 55)
        Me.p2Check3.Name = "p2Check3"
        Me.p2Check3.Size = New System.Drawing.Size(225, 17)
        Me.p2Check3.TabIndex = 34
        Me.p2Check3.Text = "He/She has at least one training objective"
        Me.p2Check3.UseVisualStyleBackColor = True
        '
        'p2Check2
        '
        Me.p2Check2.AutoSize = True
        Me.p2Check2.Location = New System.Drawing.Point(7, 39)
        Me.p2Check2.Name = "p2Check2"
        Me.p2Check2.Size = New System.Drawing.Size(144, 17)
        Me.p2Check2.TabIndex = 33
        Me.p2Check2.Text = "He/She is case manager"
        Me.p2Check2.UseVisualStyleBackColor = True
        '
        'p2Check1
        '
        Me.p2Check1.AutoSize = True
        Me.p2Check1.Location = New System.Drawing.Point(248, 13)
        Me.p2Check1.Name = "p2Check1"
        Me.p2Check1.Size = New System.Drawing.Size(80, 17)
        Me.p2Check1.TabIndex = 32
        Me.p2Check1.Text = "All Records"
        Me.p2Check1.UseVisualStyleBackColor = True
        '
        'p2Text2
        '
        Me.p2Text2.BackColor = System.Drawing.SystemColors.Control
        Me.p2Text2.Location = New System.Drawing.Point(7, 13)
        Me.p2Text2.Name = "p2Text2"
        Me.p2Text2.Size = New System.Drawing.Size(234, 20)
        Me.p2Text2.TabIndex = 31
        '
        'g2_Custom
        '
        Me.g2_Custom.Location = New System.Drawing.Point(357, 333)
        Me.g2_Custom.Name = "g2_Custom"
        Me.g2_Custom.Size = New System.Drawing.Size(57, 24)
        Me.g2_Custom.TabIndex = 30
        Me.g2_Custom.Text = "Custom"
        '
        'g2_Options
        '
        Me.g2_Options.Location = New System.Drawing.Point(298, 333)
        Me.g2_Options.Name = "g2_Options"
        Me.g2_Options.Size = New System.Drawing.Size(57, 24)
        Me.g2_Options.TabIndex = 29
        Me.g2_Options.Text = "Options"
        '
        'g2_Cancel
        '
        Me.g2_Cancel.Location = New System.Drawing.Point(241, 333)
        Me.g2_Cancel.Name = "g2_Cancel"
        Me.g2_Cancel.Size = New System.Drawing.Size(57, 24)
        Me.g2_Cancel.TabIndex = 28
        Me.g2_Cancel.Text = "Cancel"
        '
        'g2_OK
        '
        Me.g2_OK.Location = New System.Drawing.Point(184, 333)
        Me.g2_OK.Name = "g2_OK"
        Me.g2_OK.Size = New System.Drawing.Size(57, 24)
        Me.g2_OK.TabIndex = 27
        Me.g2_OK.Text = "OK"
        '
        'g2_Delete
        '
        Me.g2_Delete.Location = New System.Drawing.Point(125, 333)
        Me.g2_Delete.Name = "g2_Delete"
        Me.g2_Delete.Size = New System.Drawing.Size(57, 24)
        Me.g2_Delete.TabIndex = 26
        Me.g2_Delete.Text = "Delete"
        '
        'g2_Edit
        '
        Me.g2_Edit.Location = New System.Drawing.Point(68, 333)
        Me.g2_Edit.Name = "g2_Edit"
        Me.g2_Edit.Size = New System.Drawing.Size(57, 24)
        Me.g2_Edit.TabIndex = 25
        Me.g2_Edit.Text = "Edit"
        '
        'g2_Insert
        '
        Me.g2_Insert.Location = New System.Drawing.Point(9, 333)
        Me.g2_Insert.Name = "g2_Insert"
        Me.g2_Insert.Size = New System.Drawing.Size(57, 24)
        Me.g2_Insert.TabIndex = 24
        Me.g2_Insert.Text = "Insert"
        '
        'DataGrid2
        '
        Me.DataGrid2.BackgroundColor = System.Drawing.SystemColors.Control
        Me.DataGrid2.DataMember = ""
        Me.DataGrid2.HeaderForeColor = System.Drawing.SystemColors.ControlText
        Me.DataGrid2.Location = New System.Drawing.Point(7, 211)
        Me.DataGrid2.Name = "DataGrid2"
        Me.DataGrid2.Size = New System.Drawing.Size(409, 122)
        Me.DataGrid2.TabIndex = 23
        '
        'gOptions
        '
        Me.gOptions.Location = New System.Drawing.Point(269, 456)
        Me.gOptions.Name = "gOptions"
        Me.gOptions.Size = New System.Drawing.Size(86, 24)
        Me.gOptions.TabIndex = 22
        Me.gOptions.Text = "Undelete"
        '
        'Staff
        '
        Me.AutoScaleBaseSize = New System.Drawing.Size(5, 13)
        Me.ClientSize = New System.Drawing.Size(792, 566)
        Me.Controls.Add(Me.gOptions)
        Me.Controls.Add(Me.Check1)
        Me.Controls.Add(Me.Label1)
        Me.Controls.Add(Me.gDelete)
        Me.Controls.Add(Me.gEdit)
        Me.Controls.Add(Me.gInsert)
        Me.Controls.Add(Me.StaffGrid)
        Me.Controls.Add(Me.TabControl1)
        Me.Icon = CType(resources.GetObject("$this.Icon"), System.Drawing.Icon)
        Me.Name = "Staff"
        Me.Text = "Form1"
        Me.Controls.SetChildIndex(Me.TabControl1, 0)
        Me.Controls.SetChildIndex(Me.StaffGrid, 0)
        Me.Controls.SetChildIndex(Me.gInsert, 0)
        Me.Controls.SetChildIndex(Me.gEdit, 0)
        Me.Controls.SetChildIndex(Me.gDelete, 0)
        Me.Controls.SetChildIndex(Me.Label1, 0)
        Me.Controls.SetChildIndex(Me.Check1, 0)
        Me.Controls.SetChildIndex(Me.gOptions, 0)
        Me.Controls.SetChildIndex(Me.btnOK, 0)
        Me.Controls.SetChildIndex(Me.btnCancel, 0)
        Me.Controls.SetChildIndex(Me.btnApply, 0)
        Me.Controls.SetChildIndex(Me.btnSpellChkr, 0)
        CType(Me.StaffGrid, System.ComponentModel.ISupportInitialize).EndInit()
        Me.TabControl1.ResumeLayout(False)
        Me.Demographics.ResumeLayout(False)
        Me.GroupBox1.ResumeLayout(False)
        Me.GroupBox1.PerformLayout()
        CType(Me.NumericUpDown1, System.ComponentModel.ISupportInitialize).EndInit()
        Me.privileges.ResumeLayout(False)
        Me.GroupBox2.ResumeLayout(False)
        Me.GroupBox2.PerformLayout()
        CType(Me.DataGrid2, System.ComponentModel.ISupportInitialize).EndInit()
        Me.ResumeLayout(False)

    End Sub
    Friend WithEvents g2_OK As System.Windows.Forms.Button
    Friend WithEvents g2_Delete As System.Windows.Forms.Button
    Friend WithEvents g2_Edit As System.Windows.Forms.Button
    Friend WithEvents g2_Insert As System.Windows.Forms.Button
    Friend WithEvents DataGrid2 As System.Windows.Forms.DataGrid
    Friend WithEvents g2_Custom As System.Windows.Forms.Button
    Friend WithEvents g2_Options As System.Windows.Forms.Button
    Friend WithEvents g2_Cancel As System.Windows.Forms.Button
    Friend WithEvents p2Check1 As System.Windows.Forms.CheckBox
    Friend WithEvents p2Text2 As System.Windows.Forms.TextBox
    Friend WithEvents p2Check10 As System.Windows.Forms.CheckBox
    Friend WithEvents p2Check9 As System.Windows.Forms.CheckBox
    Friend WithEvents p2Check8 As System.Windows.Forms.CheckBox
    Friend WithEvents p2Check7 As System.Windows.Forms.CheckBox
    Friend WithEvents p2Check6 As System.Windows.Forms.CheckBox
    Friend WithEvents p2Check5 As System.Windows.Forms.CheckBox
    Friend WithEvents p2Check4 As System.Windows.Forms.CheckBox
    Friend WithEvents p2Check3 As System.Windows.Forms.CheckBox
    Friend WithEvents p2Check2 As System.Windows.Forms.CheckBox
    Friend WithEvents p2Combo1 As System.Windows.Forms.ComboBox
    Friend WithEvents p2Combo2 As System.Windows.Forms.ComboBox
    Friend WithEvents p2Combo3 As System.Windows.Forms.ComboBox
    Friend WithEvents p2Text1 As System.Windows.Forms.TextBox
    Friend WithEvents p2Check11 As System.Windows.Forms.CheckBox
    Friend WithEvents p2Check15 As System.Windows.Forms.CheckBox
    Friend WithEvents p2Check14 As System.Windows.Forms.CheckBox
    Friend WithEvents p2Check13 As System.Windows.Forms.CheckBox
    Friend WithEvents p2Check12 As System.Windows.Forms.CheckBox
    Friend WithEvents p2Check18 As System.Windows.Forms.CheckBox
    Friend WithEvents p2Check17 As System.Windows.Forms.CheckBox
    Friend WithEvents p2Check16 As System.Windows.Forms.CheckBox


End Class
