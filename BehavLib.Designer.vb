<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class BehavLib
    Inherits PPSmain.gForm
    'Form overrides dispose to clean up the component list.
    Protected Overloads Overrides Sub Dispose(ByVal disposing As Boolean)
        If disposing Then
            If Not (components Is Nothing) Then
                components.Dispose()
            End If
        End If
        MyBase.Dispose(disposing)
    End Sub
    Friend WithEvents TabControl1 As System.Windows.Forms.TabControl
    Friend WithEvents TabPage1 As System.Windows.Forms.TabPage
    Friend WithEvents TabPage2 As System.Windows.Forms.TabPage
    Friend WithEvents TabPage3 As System.Windows.Forms.TabPage
    Friend WithEvents TabPage4 As System.Windows.Forms.TabPage
    Friend WithEvents TabPage5 As System.Windows.Forms.TabPage
    Friend WithEvents Edit1 As HTextBox
    Friend WithEvents Label1 As System.Windows.Forms.Label
    Friend WithEvents Label2 As System.Windows.Forms.Label
    Friend WithEvents g1Cancel As System.Windows.Forms.Button
    Friend WithEvents g1Ok As System.Windows.Forms.Button
    Friend WithEvents g1Delete As System.Windows.Forms.Button
    Friend WithEvents g1Edit As System.Windows.Forms.Button
    Friend WithEvents g1Insert As System.Windows.Forms.Button
    Friend WithEvents DataGrid1 As System.Windows.Forms.DataGrid
    Friend WithEvents Check4 As System.Windows.Forms.CheckBox
    Friend WithEvents Check3 As System.Windows.Forms.CheckBox
    Friend WithEvents Check2 As System.Windows.Forms.CheckBox
    Friend WithEvents Hdslabel7 As System.Windows.Forms.Label
    Friend WithEvents Check1 As System.Windows.Forms.CheckBox
    Friend WithEvents g2Cancel As System.Windows.Forms.Button
    Friend WithEvents g2OK As System.Windows.Forms.Button
    Friend WithEvents g2Delete As System.Windows.Forms.Button
    Friend WithEvents g2Edit As System.Windows.Forms.Button
    Friend WithEvents g2Insert As System.Windows.Forms.Button
    Friend WithEvents DataGrid2 As System.Windows.Forms.DataGrid
    Friend WithEvents g3Cancel As System.Windows.Forms.Button
    Friend WithEvents g3OK As System.Windows.Forms.Button
    Friend WithEvents g3Delete As System.Windows.Forms.Button
    Friend WithEvents g3Edit As System.Windows.Forms.Button
    Friend WithEvents g3Insert As System.Windows.Forms.Button
    Friend WithEvents DataGrid3 As System.Windows.Forms.DataGrid
    Friend WithEvents g4Cancel As System.Windows.Forms.Button
    Friend WithEvents g4OK As System.Windows.Forms.Button
    Friend WithEvents g4Delete As System.Windows.Forms.Button
    Friend WithEvents g4Edit As System.Windows.Forms.Button
    Friend WithEvents g4Insert As System.Windows.Forms.Button
    Friend WithEvents DataGrid4 As System.Windows.Forms.DataGrid
    Friend WithEvents HTextBox1 As HTextBox
    Friend WithEvents Label3 As System.Windows.Forms.Label
    Friend WithEvents Label4 As System.Windows.Forms.Label
    Friend WithEvents Text1 As HTextBox
    Friend WithEvents Label9 As System.Windows.Forms.Label
    Friend WithEvents HTextBox2 As HTextBox
    Friend WithEvents Label5 As System.Windows.Forms.Label
    Friend WithEvents Label6 As System.Windows.Forms.Label
    Friend WithEvents CheckBox1 As System.Windows.Forms.CheckBox
    Friend WithEvents HTextBox3 As HTextBox
    Friend WithEvents Label7 As System.Windows.Forms.Label
    Friend WithEvents Label8 As System.Windows.Forms.Label
    Friend WithEvents HTextBox4 As HTextBox
    Friend WithEvents Label10 As System.Windows.Forms.Label

    'Required by the Windows Form Designer
    Private components As System.ComponentModel.IContainer

    'NOTE: The following procedure is required by the Windows Form Designer
    'It can be modified using the Windows Form Designer.  
    'Do not modify it using the code editor.
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()
        Dim resources As System.ComponentModel.ComponentResourceManager = New System.ComponentModel.ComponentResourceManager(GetType(BehavLib))
        Me.TabControl1 = New System.Windows.Forms.TabControl
        Me.TabPage1 = New System.Windows.Forms.TabPage
        Me.Check4 = New System.Windows.Forms.CheckBox
        Me.Check3 = New System.Windows.Forms.CheckBox
        Me.Check2 = New System.Windows.Forms.CheckBox
        Me.Hdslabel7 = New System.Windows.Forms.Label
        Me.Check1 = New System.Windows.Forms.CheckBox
        Me.Edit1 = New PPSmain.HTextBox
        Me.Label1 = New System.Windows.Forms.Label
        Me.Label2 = New System.Windows.Forms.Label
        Me.g1Cancel = New System.Windows.Forms.Button
        Me.g1Ok = New System.Windows.Forms.Button
        Me.g1Delete = New System.Windows.Forms.Button
        Me.g1Edit = New System.Windows.Forms.Button
        Me.g1Insert = New System.Windows.Forms.Button
        Me.DataGrid1 = New System.Windows.Forms.DataGrid
        Me.TabPage2 = New System.Windows.Forms.TabPage
        Me.HTextBox1 = New PPSmain.HTextBox
        Me.Label3 = New System.Windows.Forms.Label
        Me.Label4 = New System.Windows.Forms.Label
        Me.g2Cancel = New System.Windows.Forms.Button
        Me.g2OK = New System.Windows.Forms.Button
        Me.g2Delete = New System.Windows.Forms.Button
        Me.g2Edit = New System.Windows.Forms.Button
        Me.g2Insert = New System.Windows.Forms.Button
        Me.DataGrid2 = New System.Windows.Forms.DataGrid
        Me.TabPage3 = New System.Windows.Forms.TabPage
        Me.Text1 = New PPSmain.HTextBox
        Me.Label9 = New System.Windows.Forms.Label
        Me.HTextBox2 = New PPSmain.HTextBox
        Me.Label5 = New System.Windows.Forms.Label
        Me.Label6 = New System.Windows.Forms.Label
        Me.g3Cancel = New System.Windows.Forms.Button
        Me.g3OK = New System.Windows.Forms.Button
        Me.g3Delete = New System.Windows.Forms.Button
        Me.g3Edit = New System.Windows.Forms.Button
        Me.g3Insert = New System.Windows.Forms.Button
        Me.DataGrid3 = New System.Windows.Forms.DataGrid
        Me.TabPage4 = New System.Windows.Forms.TabPage
        Me.CheckBox1 = New System.Windows.Forms.CheckBox
        Me.HTextBox3 = New PPSmain.HTextBox
        Me.Label7 = New System.Windows.Forms.Label
        Me.Label8 = New System.Windows.Forms.Label
        Me.g4Cancel = New System.Windows.Forms.Button
        Me.g4OK = New System.Windows.Forms.Button
        Me.g4Delete = New System.Windows.Forms.Button
        Me.g4Edit = New System.Windows.Forms.Button
        Me.g4Insert = New System.Windows.Forms.Button
        Me.DataGrid4 = New System.Windows.Forms.DataGrid
        Me.TabPage5 = New System.Windows.Forms.TabPage
        Me.HTextBox4 = New PPSmain.HTextBox
        Me.Label10 = New System.Windows.Forms.Label
        Me.TabControl1.SuspendLayout()
        Me.TabPage1.SuspendLayout()
        CType(Me.DataGrid1, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.TabPage2.SuspendLayout()
        CType(Me.DataGrid2, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.TabPage3.SuspendLayout()
        CType(Me.DataGrid3, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.TabPage4.SuspendLayout()
        CType(Me.DataGrid4, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.TabPage5.SuspendLayout()
        Me.SuspendLayout()
        '
        'TabControl1
        '
        Me.TabControl1.Controls.Add(Me.TabPage1)
        Me.TabControl1.Controls.Add(Me.TabPage2)
        Me.TabControl1.Controls.Add(Me.TabPage3)
        Me.TabControl1.Controls.Add(Me.TabPage4)
        Me.TabControl1.Controls.Add(Me.TabPage5)
        Me.TabControl1.Location = New System.Drawing.Point(-2, 0)
        Me.TabControl1.Name = "TabControl1"
        Me.TabControl1.SelectedIndex = 0
        Me.TabControl1.Size = New System.Drawing.Size(796, 538)
        Me.TabControl1.TabIndex = 5
        '
        'TabPage1
        '
        Me.TabPage1.BackColor = System.Drawing.SystemColors.Control
        Me.TabPage1.Controls.Add(Me.Check4)
        Me.TabPage1.Controls.Add(Me.Check3)
        Me.TabPage1.Controls.Add(Me.Check2)
        Me.TabPage1.Controls.Add(Me.Hdslabel7)
        Me.TabPage1.Controls.Add(Me.Check1)
        Me.TabPage1.Controls.Add(Me.Edit1)
        Me.TabPage1.Controls.Add(Me.Label1)
        Me.TabPage1.Controls.Add(Me.Label2)
        Me.TabPage1.Controls.Add(Me.g1Cancel)
        Me.TabPage1.Controls.Add(Me.g1Ok)
        Me.TabPage1.Controls.Add(Me.g1Delete)
        Me.TabPage1.Controls.Add(Me.g1Edit)
        Me.TabPage1.Controls.Add(Me.g1Insert)
        Me.TabPage1.Controls.Add(Me.DataGrid1)
        Me.TabPage1.Location = New System.Drawing.Point(4, 22)
        Me.TabPage1.Name = "TabPage1"
        Me.TabPage1.Padding = New System.Windows.Forms.Padding(3)
        Me.TabPage1.Size = New System.Drawing.Size(788, 512)
        Me.TabPage1.TabIndex = 0
        Me.TabPage1.Text = "Responses"
        '
        'Check4
        '
        Me.Check4.AutoSize = True
        Me.Check4.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Check4.Location = New System.Drawing.Point(409, 451)
        Me.Check4.Name = "Check4"
        Me.Check4.Size = New System.Drawing.Size(135, 17)
        Me.Check4.TabIndex = 52
        Me.Check4.Text = "Restrictive Intervention"
        Me.Check4.UseVisualStyleBackColor = True
        '
        'Check3
        '
        Me.Check3.AutoSize = True
        Me.Check3.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Check3.Location = New System.Drawing.Point(556, 428)
        Me.Check3.Name = "Check3"
        Me.Check3.Size = New System.Drawing.Size(72, 17)
        Me.Check3.TabIndex = 51
        Me.Check3.Text = "Advocate"
        Me.Check3.UseVisualStyleBackColor = True
        '
        'Check2
        '
        Me.Check2.AutoSize = True
        Me.Check2.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Check2.Location = New System.Drawing.Point(461, 428)
        Me.Check2.Name = "Check2"
        Me.Check2.Size = New System.Drawing.Size(76, 17)
        Me.Check2.TabIndex = 50
        Me.Check2.Text = "Supervisor"
        Me.Check2.UseVisualStyleBackColor = True
        '
        'Hdslabel7
        '
        Me.Hdslabel7.AutoSize = True
        Me.Hdslabel7.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Hdslabel7.Location = New System.Drawing.Point(409, 428)
        Me.Hdslabel7.Name = "Hdslabel7"
        Me.Hdslabel7.Size = New System.Drawing.Size(37, 13)
        Me.Hdslabel7.TabIndex = 49
        Me.Hdslabel7.Text = "Notify:"
        '
        'Check1
        '
        Me.Check1.AutoSize = True
        Me.Check1.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Check1.Location = New System.Drawing.Point(409, 409)
        Me.Check1.Name = "Check1"
        Me.Check1.Size = New System.Drawing.Size(240, 17)
        Me.Check1.TabIndex = 48
        Me.Check1.Text = "Use for non-program emergency interventions"
        Me.Check1.UseVisualStyleBackColor = True
        '
        'Edit1
        '
        Me.Edit1.AcceptsReturn = True
        Me.Edit1.AcceptsTab = True
        Me.Edit1.Location = New System.Drawing.Point(409, 45)
        Me.Edit1.Multiline = True
        Me.Edit1.Name = "Edit1"
        Me.Edit1.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.Edit1.Size = New System.Drawing.Size(371, 353)
        Me.Edit1.TabIndex = 47
        '
        'Label1
        '
        Me.Label1.AutoSize = True
        Me.Label1.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label1.Location = New System.Drawing.Point(409, 24)
        Me.Label1.Name = "Label1"
        Me.Label1.Size = New System.Drawing.Size(157, 13)
        Me.Label1.TabIndex = 46
        Me.Label1.Text = "How and under what conditions"
        '
        'Label2
        '
        Me.Label2.AutoSize = True
        Me.Label2.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label2.Location = New System.Drawing.Point(409, 8)
        Me.Label2.Name = "Label2"
        Me.Label2.Size = New System.Drawing.Size(80, 13)
        Me.Label2.TabIndex = 45
        Me.Label2.Text = "<intervention>: "
        '
        'g1Cancel
        '
        Me.g1Cancel.Location = New System.Drawing.Point(240, 485)
        Me.g1Cancel.Name = "g1Cancel"
        Me.g1Cancel.Size = New System.Drawing.Size(60, 24)
        Me.g1Cancel.TabIndex = 44
        Me.g1Cancel.Text = "Cancel"
        '
        'g1Ok
        '
        Me.g1Ok.Location = New System.Drawing.Point(181, 485)
        Me.g1Ok.Name = "g1Ok"
        Me.g1Ok.Size = New System.Drawing.Size(60, 24)
        Me.g1Ok.TabIndex = 43
        Me.g1Ok.Text = "OK"
        '
        'g1Delete
        '
        Me.g1Delete.Location = New System.Drawing.Point(121, 485)
        Me.g1Delete.Name = "g1Delete"
        Me.g1Delete.Size = New System.Drawing.Size(60, 24)
        Me.g1Delete.TabIndex = 42
        Me.g1Delete.Text = "Delete"
        '
        'g1Edit
        '
        Me.g1Edit.Location = New System.Drawing.Point(62, 485)
        Me.g1Edit.Name = "g1Edit"
        Me.g1Edit.Size = New System.Drawing.Size(60, 24)
        Me.g1Edit.TabIndex = 41
        Me.g1Edit.Text = "Edit"
        '
        'g1Insert
        '
        Me.g1Insert.Location = New System.Drawing.Point(2, 485)
        Me.g1Insert.Name = "g1Insert"
        Me.g1Insert.Size = New System.Drawing.Size(60, 24)
        Me.g1Insert.TabIndex = 40
        Me.g1Insert.Text = "Insert"
        '
        'DataGrid1
        '
        Me.DataGrid1.BackgroundColor = System.Drawing.SystemColors.Control
        Me.DataGrid1.DataMember = ""
        Me.DataGrid1.HeaderForeColor = System.Drawing.SystemColors.ControlText
        Me.DataGrid1.Location = New System.Drawing.Point(3, 3)
        Me.DataGrid1.Name = "DataGrid1"
        Me.DataGrid1.Size = New System.Drawing.Size(398, 480)
        Me.DataGrid1.TabIndex = 39
        '
        'TabPage2
        '
        Me.TabPage2.BackColor = System.Drawing.SystemColors.Control
        Me.TabPage2.Controls.Add(Me.HTextBox1)
        Me.TabPage2.Controls.Add(Me.Label3)
        Me.TabPage2.Controls.Add(Me.Label4)
        Me.TabPage2.Controls.Add(Me.g2Cancel)
        Me.TabPage2.Controls.Add(Me.g2OK)
        Me.TabPage2.Controls.Add(Me.g2Delete)
        Me.TabPage2.Controls.Add(Me.g2Edit)
        Me.TabPage2.Controls.Add(Me.g2Insert)
        Me.TabPage2.Controls.Add(Me.DataGrid2)
        Me.TabPage2.Location = New System.Drawing.Point(4, 22)
        Me.TabPage2.Name = "TabPage2"
        Me.TabPage2.Padding = New System.Windows.Forms.Padding(3)
        Me.TabPage2.Size = New System.Drawing.Size(788, 512)
        Me.TabPage2.TabIndex = 1
        Me.TabPage2.Text = "Replacement Behaviors"
        '
        'HTextBox1
        '
        Me.HTextBox1.AcceptsReturn = True
        Me.HTextBox1.AcceptsTab = True
        Me.HTextBox1.Location = New System.Drawing.Point(408, 40)
        Me.HTextBox1.Multiline = True
        Me.HTextBox1.Name = "HTextBox1"
        Me.HTextBox1.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.HTextBox1.Size = New System.Drawing.Size(371, 442)
        Me.HTextBox1.TabIndex = 53
        '
        'Label3
        '
        Me.Label3.AutoSize = True
        Me.Label3.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label3.Location = New System.Drawing.Point(408, 19)
        Me.Label3.Name = "Label3"
        Me.Label3.Size = New System.Drawing.Size(121, 13)
        Me.Label3.TabIndex = 52
        Me.Label3.Text = "<replacement behavior>"
        '
        'Label4
        '
        Me.Label4.AutoSize = True
        Me.Label4.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label4.Location = New System.Drawing.Point(408, 3)
        Me.Label4.Name = "Label4"
        Me.Label4.Size = New System.Drawing.Size(142, 13)
        Me.Label4.TabIndex = 51
        Me.Label4.Text = "How to train and encourage "
        '
        'g2Cancel
        '
        Me.g2Cancel.Location = New System.Drawing.Point(241, 485)
        Me.g2Cancel.Name = "g2Cancel"
        Me.g2Cancel.Size = New System.Drawing.Size(60, 24)
        Me.g2Cancel.TabIndex = 50
        Me.g2Cancel.Text = "Cancel"
        '
        'g2OK
        '
        Me.g2OK.Location = New System.Drawing.Point(182, 485)
        Me.g2OK.Name = "g2OK"
        Me.g2OK.Size = New System.Drawing.Size(60, 24)
        Me.g2OK.TabIndex = 49
        Me.g2OK.Text = "OK"
        '
        'g2Delete
        '
        Me.g2Delete.Location = New System.Drawing.Point(122, 485)
        Me.g2Delete.Name = "g2Delete"
        Me.g2Delete.Size = New System.Drawing.Size(60, 24)
        Me.g2Delete.TabIndex = 48
        Me.g2Delete.Text = "Delete"
        '
        'g2Edit
        '
        Me.g2Edit.Location = New System.Drawing.Point(63, 485)
        Me.g2Edit.Name = "g2Edit"
        Me.g2Edit.Size = New System.Drawing.Size(60, 24)
        Me.g2Edit.TabIndex = 47
        Me.g2Edit.Text = "Edit"
        '
        'g2Insert
        '
        Me.g2Insert.Location = New System.Drawing.Point(3, 485)
        Me.g2Insert.Name = "g2Insert"
        Me.g2Insert.Size = New System.Drawing.Size(60, 24)
        Me.g2Insert.TabIndex = 46
        Me.g2Insert.Text = "Insert"
        '
        'DataGrid2
        '
        Me.DataGrid2.BackgroundColor = System.Drawing.SystemColors.Control
        Me.DataGrid2.DataMember = ""
        Me.DataGrid2.HeaderForeColor = System.Drawing.SystemColors.ControlText
        Me.DataGrid2.Location = New System.Drawing.Point(4, 3)
        Me.DataGrid2.Name = "DataGrid2"
        Me.DataGrid2.Size = New System.Drawing.Size(398, 480)
        Me.DataGrid2.TabIndex = 45
        '
        'TabPage3
        '
        Me.TabPage3.BackColor = System.Drawing.SystemColors.Control
        Me.TabPage3.Controls.Add(Me.Text1)
        Me.TabPage3.Controls.Add(Me.Label9)
        Me.TabPage3.Controls.Add(Me.HTextBox2)
        Me.TabPage3.Controls.Add(Me.Label5)
        Me.TabPage3.Controls.Add(Me.Label6)
        Me.TabPage3.Controls.Add(Me.g3Cancel)
        Me.TabPage3.Controls.Add(Me.g3OK)
        Me.TabPage3.Controls.Add(Me.g3Delete)
        Me.TabPage3.Controls.Add(Me.g3Edit)
        Me.TabPage3.Controls.Add(Me.g3Insert)
        Me.TabPage3.Controls.Add(Me.DataGrid3)
        Me.TabPage3.Location = New System.Drawing.Point(4, 22)
        Me.TabPage3.Name = "TabPage3"
        Me.TabPage3.Size = New System.Drawing.Size(788, 512)
        Me.TabPage3.TabIndex = 2
        Me.TabPage3.Text = "Preventive Measures"
        '
        'Text1
        '
        Me.Text1.Location = New System.Drawing.Point(481, 454)
        Me.Text1.Name = "Text1"
        Me.Text1.Size = New System.Drawing.Size(296, 20)
        Me.Text1.TabIndex = 58
        '
        'Label9
        '
        Me.Label9.AutoSize = True
        Me.Label9.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label9.Location = New System.Drawing.Point(404, 454)
        Me.Label9.Name = "Label9"
        Me.Label9.Size = New System.Drawing.Size(68, 13)
        Me.Label9.TabIndex = 57
        Me.Label9.Text = "When Done:"
        '
        'HTextBox2
        '
        Me.HTextBox2.AcceptsReturn = True
        Me.HTextBox2.AcceptsTab = True
        Me.HTextBox2.Location = New System.Drawing.Point(407, 40)
        Me.HTextBox2.Multiline = True
        Me.HTextBox2.Name = "HTextBox2"
        Me.HTextBox2.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.HTextBox2.Size = New System.Drawing.Size(371, 407)
        Me.HTextBox2.TabIndex = 56
        '
        'Label5
        '
        Me.Label5.AutoSize = True
        Me.Label5.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label5.Location = New System.Drawing.Point(407, 19)
        Me.Label5.Name = "Label5"
        Me.Label5.Size = New System.Drawing.Size(74, 13)
        Me.Label5.TabIndex = 55
        Me.Label5.Text = "<intervention>"
        '
        'Label6
        '
        Me.Label6.AutoSize = True
        Me.Label6.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label6.Location = New System.Drawing.Point(407, 3)
        Me.Label6.Name = "Label6"
        Me.Label6.Size = New System.Drawing.Size(87, 13)
        Me.Label6.TabIndex = 54
        Me.Label6.Text = "How staff will do "
        '
        'g3Cancel
        '
        Me.g3Cancel.Location = New System.Drawing.Point(240, 485)
        Me.g3Cancel.Name = "g3Cancel"
        Me.g3Cancel.Size = New System.Drawing.Size(60, 24)
        Me.g3Cancel.TabIndex = 50
        Me.g3Cancel.Text = "Cancel"
        '
        'g3OK
        '
        Me.g3OK.Location = New System.Drawing.Point(181, 485)
        Me.g3OK.Name = "g3OK"
        Me.g3OK.Size = New System.Drawing.Size(60, 24)
        Me.g3OK.TabIndex = 49
        Me.g3OK.Text = "OK"
        '
        'g3Delete
        '
        Me.g3Delete.Location = New System.Drawing.Point(121, 485)
        Me.g3Delete.Name = "g3Delete"
        Me.g3Delete.Size = New System.Drawing.Size(60, 24)
        Me.g3Delete.TabIndex = 48
        Me.g3Delete.Text = "Delete"
        '
        'g3Edit
        '
        Me.g3Edit.Location = New System.Drawing.Point(62, 485)
        Me.g3Edit.Name = "g3Edit"
        Me.g3Edit.Size = New System.Drawing.Size(60, 24)
        Me.g3Edit.TabIndex = 47
        Me.g3Edit.Text = "Edit"
        '
        'g3Insert
        '
        Me.g3Insert.Location = New System.Drawing.Point(2, 485)
        Me.g3Insert.Name = "g3Insert"
        Me.g3Insert.Size = New System.Drawing.Size(60, 24)
        Me.g3Insert.TabIndex = 46
        Me.g3Insert.Text = "Insert"
        '
        'DataGrid3
        '
        Me.DataGrid3.BackgroundColor = System.Drawing.SystemColors.Control
        Me.DataGrid3.DataMember = ""
        Me.DataGrid3.HeaderForeColor = System.Drawing.SystemColors.ControlText
        Me.DataGrid3.Location = New System.Drawing.Point(3, 3)
        Me.DataGrid3.Name = "DataGrid3"
        Me.DataGrid3.Size = New System.Drawing.Size(398, 480)
        Me.DataGrid3.TabIndex = 45
        '
        'TabPage4
        '
        Me.TabPage4.BackColor = System.Drawing.SystemColors.Control
        Me.TabPage4.Controls.Add(Me.CheckBox1)
        Me.TabPage4.Controls.Add(Me.HTextBox3)
        Me.TabPage4.Controls.Add(Me.Label7)
        Me.TabPage4.Controls.Add(Me.Label8)
        Me.TabPage4.Controls.Add(Me.g4Cancel)
        Me.TabPage4.Controls.Add(Me.g4OK)
        Me.TabPage4.Controls.Add(Me.g4Delete)
        Me.TabPage4.Controls.Add(Me.g4Edit)
        Me.TabPage4.Controls.Add(Me.g4Insert)
        Me.TabPage4.Controls.Add(Me.DataGrid4)
        Me.TabPage4.Location = New System.Drawing.Point(4, 22)
        Me.TabPage4.Name = "TabPage4"
        Me.TabPage4.Size = New System.Drawing.Size(788, 512)
        Me.TabPage4.TabIndex = 3
        Me.TabPage4.Text = "ABC Factors"
        '
        'CheckBox1
        '
        Me.CheckBox1.AutoSize = True
        Me.CheckBox1.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.CheckBox1.Location = New System.Drawing.Point(408, 458)
        Me.CheckBox1.Name = "CheckBox1"
        Me.CheckBox1.Size = New System.Drawing.Size(240, 17)
        Me.CheckBox1.TabIndex = 57
        Me.CheckBox1.Text = "Use for non-program emergency interventions"
        Me.CheckBox1.UseVisualStyleBackColor = True
        '
        'HTextBox3
        '
        Me.HTextBox3.AcceptsReturn = True
        Me.HTextBox3.AcceptsTab = True
        Me.HTextBox3.Location = New System.Drawing.Point(407, 40)
        Me.HTextBox3.Multiline = True
        Me.HTextBox3.Name = "HTextBox3"
        Me.HTextBox3.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.HTextBox3.Size = New System.Drawing.Size(371, 411)
        Me.HTextBox3.TabIndex = 56
        '
        'Label7
        '
        Me.Label7.AutoSize = True
        Me.Label7.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label7.Location = New System.Drawing.Point(407, 19)
        Me.Label7.Name = "Label7"
        Me.Label7.Size = New System.Drawing.Size(131, 13)
        Me.Label7.TabIndex = 55
        Me.Label7.Text = "<ABC factor>, one per line"
        '
        'Label8
        '
        Me.Label8.AutoSize = True
        Me.Label8.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label8.Location = New System.Drawing.Point(407, 3)
        Me.Label8.Name = "Label8"
        Me.Label8.Size = New System.Drawing.Size(63, 13)
        Me.Label8.TabIndex = 54
        Me.Label8.Text = "Choices for "
        '
        'g4Cancel
        '
        Me.g4Cancel.Location = New System.Drawing.Point(240, 485)
        Me.g4Cancel.Name = "g4Cancel"
        Me.g4Cancel.Size = New System.Drawing.Size(60, 24)
        Me.g4Cancel.TabIndex = 50
        Me.g4Cancel.Text = "Cancel"
        '
        'g4OK
        '
        Me.g4OK.Location = New System.Drawing.Point(181, 485)
        Me.g4OK.Name = "g4OK"
        Me.g4OK.Size = New System.Drawing.Size(60, 24)
        Me.g4OK.TabIndex = 49
        Me.g4OK.Text = "OK"
        '
        'g4Delete
        '
        Me.g4Delete.Location = New System.Drawing.Point(121, 485)
        Me.g4Delete.Name = "g4Delete"
        Me.g4Delete.Size = New System.Drawing.Size(60, 24)
        Me.g4Delete.TabIndex = 48
        Me.g4Delete.Text = "Delete"
        '
        'g4Edit
        '
        Me.g4Edit.Location = New System.Drawing.Point(62, 485)
        Me.g4Edit.Name = "g4Edit"
        Me.g4Edit.Size = New System.Drawing.Size(60, 24)
        Me.g4Edit.TabIndex = 47
        Me.g4Edit.Text = "Edit"
        '
        'g4Insert
        '
        Me.g4Insert.Location = New System.Drawing.Point(2, 485)
        Me.g4Insert.Name = "g4Insert"
        Me.g4Insert.Size = New System.Drawing.Size(60, 24)
        Me.g4Insert.TabIndex = 46
        Me.g4Insert.Text = "Insert"
        '
        'DataGrid4
        '
        Me.DataGrid4.BackgroundColor = System.Drawing.SystemColors.Control
        Me.DataGrid4.DataMember = ""
        Me.DataGrid4.HeaderForeColor = System.Drawing.SystemColors.ControlText
        Me.DataGrid4.Location = New System.Drawing.Point(3, 3)
        Me.DataGrid4.Name = "DataGrid4"
        Me.DataGrid4.Size = New System.Drawing.Size(398, 480)
        Me.DataGrid4.TabIndex = 45
        '
        'TabPage5
        '
        Me.TabPage5.BackColor = System.Drawing.SystemColors.Control
        Me.TabPage5.Controls.Add(Me.HTextBox4)
        Me.TabPage5.Controls.Add(Me.Label10)
        Me.TabPage5.Location = New System.Drawing.Point(4, 22)
        Me.TabPage5.Name = "TabPage5"
        Me.TabPage5.Size = New System.Drawing.Size(788, 512)
        Me.TabPage5.TabIndex = 4
        Me.TabPage5.Text = "Data Recording Policy"
        '
        'HTextBox4
        '
        Me.HTextBox4.AcceptsReturn = True
        Me.HTextBox4.AcceptsTab = True
        Me.HTextBox4.Location = New System.Drawing.Point(10, 27)
        Me.HTextBox4.Multiline = True
        Me.HTextBox4.Name = "HTextBox4"
        Me.HTextBox4.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.HTextBox4.Size = New System.Drawing.Size(765, 475)
        Me.HTextBox4.TabIndex = 56
        '
        'Label10
        '
        Me.Label10.AutoSize = True
        Me.Label10.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label10.Location = New System.Drawing.Point(4, 5)
        Me.Label10.Name = "Label10"
        Me.Label10.Size = New System.Drawing.Size(484, 13)
        Me.Label10.TabIndex = 55
        Me.Label10.Text = "Behaviors which are not targeted for reduction must be entered if and only if the" & _
            "se conditions are met:"
        '
        'BehavLib
        '
        Me.AutoScaleBaseSize = New System.Drawing.Size(5, 13)
        Me.ClientSize = New System.Drawing.Size(792, 566)
        Me.Controls.Add(Me.TabControl1)
        Me.Icon = CType(resources.GetObject("$this.Icon"), System.Drawing.Icon)
        Me.Name = "BehavLib"
        Me.Text = "Behavioral Libraries"
        Me.Controls.SetChildIndex(Me.btnOK, 0)
        Me.Controls.SetChildIndex(Me.btnCancel, 0)
        Me.Controls.SetChildIndex(Me.btnApply, 0)
        Me.Controls.SetChildIndex(Me.btnSpellChkr, 0)
        Me.Controls.SetChildIndex(Me.TabControl1, 0)
        Me.TabControl1.ResumeLayout(False)
        Me.TabPage1.ResumeLayout(False)
        Me.TabPage1.PerformLayout()
        CType(Me.DataGrid1, System.ComponentModel.ISupportInitialize).EndInit()
        Me.TabPage2.ResumeLayout(False)
        Me.TabPage2.PerformLayout()
        CType(Me.DataGrid2, System.ComponentModel.ISupportInitialize).EndInit()
        Me.TabPage3.ResumeLayout(False)
        Me.TabPage3.PerformLayout()
        CType(Me.DataGrid3, System.ComponentModel.ISupportInitialize).EndInit()
        Me.TabPage4.ResumeLayout(False)
        Me.TabPage4.PerformLayout()
        CType(Me.DataGrid4, System.ComponentModel.ISupportInitialize).EndInit()
        Me.TabPage5.ResumeLayout(False)
        Me.TabPage5.PerformLayout()
        Me.ResumeLayout(False)

    End Sub

    Public Sub New()

        '' This call is required by the Windows Form Designer.
        'InitializeComponent()
        'cusBehaviorBehavLib = New cusBehaviorBehavLib
        '' Add any initialization after the InitializeComponent() call.

    End Sub
End Class
