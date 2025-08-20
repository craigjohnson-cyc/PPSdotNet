<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class ProgLib
    Inherits PPSmain.gForm


    Public Sub New()
        MyBase.New()

        'This call is required by the Windows Form Designer.
        InitializeComponent()

        'Add any initialization after the InitializeComponent() call
        'cusBehaviorProgLib = New cusBehaviorProgLib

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
    Friend WithEvents g1OK As System.Windows.Forms.Button
    Friend WithEvents g1Delete As System.Windows.Forms.Button
    Friend WithEvents g1Edit As System.Windows.Forms.Button
    Friend WithEvents g1Insert As System.Windows.Forms.Button
    Friend WithEvents DataGrid1 As System.Windows.Forms.DataGrid
    Friend WithEvents TabControl1 As System.Windows.Forms.TabControl
    Friend WithEvents TabPage1 As System.Windows.Forms.TabPage
    Friend WithEvents TabPage2 As System.Windows.Forms.TabPage
    Friend WithEvents Label8 As System.Windows.Forms.Label
    Friend WithEvents Label7 As System.Windows.Forms.Label
    Friend WithEvents Label6 As System.Windows.Forms.Label
    Friend WithEvents Label5 As System.Windows.Forms.Label
    Friend WithEvents Label4 As System.Windows.Forms.Label
    Friend WithEvents Label3 As System.Windows.Forms.Label
    Friend WithEvents Label2 As System.Windows.Forms.Label
    Friend WithEvents Label1 As System.Windows.Forms.Label
    Friend WithEvents Combo2 As System.Windows.Forms.ComboBox
    Friend WithEvents Combo1 As System.Windows.Forms.ComboBox
    Friend WithEvents Text6 As HTextBox
    Friend WithEvents Text5 As HTextBox
    Friend WithEvents Text1 As HTextBox
    Friend WithEvents Text4 As HTextBox
    Friend WithEvents Text3 As HTextBox
    Friend WithEvents Text2 As HTextBox
    Friend WithEvents TabControl2 As System.Windows.Forms.TabControl
    Friend WithEvents TabPage3 As System.Windows.Forms.TabPage
    Friend WithEvents TabPage4 As System.Windows.Forms.TabPage
    Friend WithEvents pf2p1Edit1 As HTextBox
    Friend WithEvents pf2p2Edit1 As HTextBox
    Friend WithEvents TabPage5 As System.Windows.Forms.TabPage
    Friend WithEvents pf2p3Edit1 As HTextBox
    Friend WithEvents TabPage6 As System.Windows.Forms.TabPage
    Friend WithEvents pf2p4Edit1 As HTextBox
    Friend WithEvents TabPage7 As System.Windows.Forms.TabPage
    Friend WithEvents pf2p5Edit1 As HTextBox
    Friend WithEvents TabPage8 As System.Windows.Forms.TabPage
    Friend WithEvents pf2p6Edit1 As HTextBox
    Friend WithEvents pf1p2_label10 As System.Windows.Forms.Label
    Friend WithEvents pf1p2_label3 As System.Windows.Forms.Label
    Friend WithEvents pf1p2_OptionGroup2 As System.Windows.Forms.GroupBox
    Friend WithEvents pf1p2_og2_Option2 As System.Windows.Forms.RadioButton
    Friend WithEvents pf1p2_og2_Option1 As System.Windows.Forms.RadioButton
    Friend WithEvents pf1p2_OptionGroup3 As System.Windows.Forms.GroupBox
    Friend WithEvents pf1p2_og3_Option3 As System.Windows.Forms.RadioButton
    Friend WithEvents pf1p2_og3_Option2 As System.Windows.Forms.RadioButton
    Friend WithEvents pf1p2_og3_Option1 As System.Windows.Forms.RadioButton
    Friend WithEvents pf1p2_OptionGroup1 As System.Windows.Forms.GroupBox
    Friend WithEvents pf1p2_og1_Option2 As System.Windows.Forms.RadioButton
    Friend WithEvents pf1p2_og1_Option1 As System.Windows.Forms.RadioButton
    Friend WithEvents pf1p2Edit2 As System.Windows.Forms.TextBox
    Friend WithEvents pf1p2_label9 As System.Windows.Forms.Label
    Friend WithEvents pf1p2_label8 As System.Windows.Forms.Label
    Friend WithEvents pf1p2_label7 As System.Windows.Forms.Label
    Friend WithEvents pf1p2_Text1 As HTextBox
    Friend WithEvents pf1p2_OptionGroup4 As System.Windows.Forms.GroupBox
    Friend WithEvents pf1p2_og4_Option1 As System.Windows.Forms.RadioButton
    Friend WithEvents Label9 As System.Windows.Forms.Label
    Friend WithEvents pf1p2_og4_Option2 As System.Windows.Forms.RadioButton
    Friend WithEvents pf1p2Edit1 As System.Windows.Forms.TextBox
    Friend WithEvents TabPage9 As System.Windows.Forms.TabPage
    Friend WithEvents pf2p7Edit1 As HTextBox
    Friend WithEvents TabPage10 As System.Windows.Forms.TabPage
    Friend WithEvents pf2p8Edit1 As HTextBox
    Friend WithEvents pf1_p2_label10 As System.Windows.Forms.Label
    Friend WithEvents pf1_p2_label3 As System.Windows.Forms.Label
    Friend WithEvents pf1_p2_OptionGroup2 As System.Windows.Forms.GroupBox
    Friend WithEvents pf1_p2_og2_Option2 As System.Windows.Forms.RadioButton
    Friend WithEvents pf1_p2_og2_Option1 As System.Windows.Forms.RadioButton
    Friend WithEvents pf1_p2_OptionGroup3 As System.Windows.Forms.GroupBox
    Friend WithEvents pf1_p2_og3_Option3 As System.Windows.Forms.RadioButton
    Friend WithEvents pf1_p2_og3_Option2 As System.Windows.Forms.RadioButton
    Friend WithEvents pf1_p2_og3_Option1 As System.Windows.Forms.RadioButton
    Friend WithEvents pf1_p2_OptionGroup1 As System.Windows.Forms.GroupBox
    Friend WithEvents pf1_p2_og1_Option2 As System.Windows.Forms.RadioButton
    Friend WithEvents pf1_p2_og1_Option1 As System.Windows.Forms.RadioButton
    Friend WithEvents pf1_p2_Edit2 As System.Windows.Forms.TextBox
    Friend WithEvents pf1_p2_label9 As System.Windows.Forms.Label
    Friend WithEvents pf1_p2_label8 As System.Windows.Forms.Label
    Friend WithEvents pf1_p2_label7 As System.Windows.Forms.Label
    Friend WithEvents pf1_p2_Text1 As HTextBox
    Friend WithEvents pf1_p2_OptionGroup4 As System.Windows.Forms.GroupBox
    Friend WithEvents pf1_p2_og4_Option1 As System.Windows.Forms.RadioButton
    Friend WithEvents Label10 As System.Windows.Forms.Label
    Friend WithEvents pf1_p2_og4_Option2 As System.Windows.Forms.RadioButton
    Friend WithEvents pf1_p2_Edit1 As System.Windows.Forms.TextBox

    'Required by the Windows Form Designer
    Private components As System.ComponentModel.IContainer

    'NOTE: The following procedure is required by the Windows Form Designer
    'It can be modified using the Windows Form Designer.  
    'Do not modify it using the code editor.
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()
        Dim resources As System.ComponentModel.ComponentResourceManager = New System.ComponentModel.ComponentResourceManager(GetType(ProgLib))
        Me.g1Cancel = New System.Windows.Forms.Button
        Me.g1OK = New System.Windows.Forms.Button
        Me.g1Delete = New System.Windows.Forms.Button
        Me.g1Edit = New System.Windows.Forms.Button
        Me.g1Insert = New System.Windows.Forms.Button
        Me.DataGrid1 = New System.Windows.Forms.DataGrid
        Me.TabControl1 = New System.Windows.Forms.TabControl
        Me.TabPage1 = New System.Windows.Forms.TabPage
        Me.TabControl2 = New System.Windows.Forms.TabControl
        Me.TabPage3 = New System.Windows.Forms.TabPage
        Me.pf2p1Edit1 = New PPSmain.HTextBox
        Me.TabPage4 = New System.Windows.Forms.TabPage
        Me.pf2p2Edit1 = New PPSmain.HTextBox
        Me.TabPage5 = New System.Windows.Forms.TabPage
        Me.pf2p3Edit1 = New PPSmain.HTextBox
        Me.TabPage6 = New System.Windows.Forms.TabPage
        Me.pf2p4Edit1 = New PPSmain.HTextBox
        Me.TabPage7 = New System.Windows.Forms.TabPage
        Me.pf2p5Edit1 = New PPSmain.HTextBox
        Me.TabPage8 = New System.Windows.Forms.TabPage
        Me.pf2p6Edit1 = New PPSmain.HTextBox
        Me.TabPage9 = New System.Windows.Forms.TabPage
        Me.pf2p7Edit1 = New PPSmain.HTextBox
        Me.TabPage10 = New System.Windows.Forms.TabPage
        Me.pf2p8Edit1 = New PPSmain.HTextBox
        Me.Combo2 = New System.Windows.Forms.ComboBox
        Me.Combo1 = New System.Windows.Forms.ComboBox
        Me.Text6 = New PPSmain.HTextBox
        Me.Text5 = New PPSmain.HTextBox
        Me.Text1 = New PPSmain.HTextBox
        Me.Text4 = New PPSmain.HTextBox
        Me.Text3 = New PPSmain.HTextBox
        Me.Text2 = New PPSmain.HTextBox
        Me.Label8 = New System.Windows.Forms.Label
        Me.Label7 = New System.Windows.Forms.Label
        Me.Label6 = New System.Windows.Forms.Label
        Me.Label5 = New System.Windows.Forms.Label
        Me.Label4 = New System.Windows.Forms.Label
        Me.Label3 = New System.Windows.Forms.Label
        Me.Label2 = New System.Windows.Forms.Label
        Me.Label1 = New System.Windows.Forms.Label
        Me.TabPage2 = New System.Windows.Forms.TabPage
        Me.pf1_p2_label10 = New System.Windows.Forms.Label
        Me.pf1_p2_label3 = New System.Windows.Forms.Label
        Me.pf1_p2_OptionGroup2 = New System.Windows.Forms.GroupBox
        Me.pf1_p2_og2_Option2 = New System.Windows.Forms.RadioButton
        Me.pf1_p2_og2_Option1 = New System.Windows.Forms.RadioButton
        Me.pf1_p2_OptionGroup3 = New System.Windows.Forms.GroupBox
        Me.pf1_p2_og3_Option3 = New System.Windows.Forms.RadioButton
        Me.pf1_p2_og3_Option2 = New System.Windows.Forms.RadioButton
        Me.pf1_p2_og3_Option1 = New System.Windows.Forms.RadioButton
        Me.pf1_p2_OptionGroup1 = New System.Windows.Forms.GroupBox
        Me.pf1_p2_og1_Option2 = New System.Windows.Forms.RadioButton
        Me.pf1_p2_og1_Option1 = New System.Windows.Forms.RadioButton
        Me.pf1_p2_Edit2 = New System.Windows.Forms.TextBox
        Me.pf1_p2_label9 = New System.Windows.Forms.Label
        Me.pf1_p2_label8 = New System.Windows.Forms.Label
        Me.pf1_p2_label7 = New System.Windows.Forms.Label
        Me.pf1_p2_Text1 = New PPSmain.HTextBox
        Me.pf1_p2_OptionGroup4 = New System.Windows.Forms.GroupBox
        Me.pf1_p2_og4_Option1 = New System.Windows.Forms.RadioButton
        Me.Label10 = New System.Windows.Forms.Label
        Me.pf1_p2_og4_Option2 = New System.Windows.Forms.RadioButton
        Me.pf1_p2_Edit1 = New System.Windows.Forms.TextBox
        Me.Label9 = New System.Windows.Forms.Label
        Me.g1Options = New System.Windows.Forms.Button
        Me.g1Custom = New System.Windows.Forms.Button
        CType(Me.DataGrid1, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.TabControl1.SuspendLayout()
        Me.TabPage1.SuspendLayout()
        Me.TabControl2.SuspendLayout()
        Me.TabPage3.SuspendLayout()
        Me.TabPage4.SuspendLayout()
        Me.TabPage5.SuspendLayout()
        Me.TabPage6.SuspendLayout()
        Me.TabPage7.SuspendLayout()
        Me.TabPage8.SuspendLayout()
        Me.TabPage9.SuspendLayout()
        Me.TabPage10.SuspendLayout()
        Me.TabPage2.SuspendLayout()
        Me.pf1_p2_OptionGroup2.SuspendLayout()
        Me.pf1_p2_OptionGroup3.SuspendLayout()
        Me.pf1_p2_OptionGroup1.SuspendLayout()
        Me.pf1_p2_OptionGroup4.SuspendLayout()
        Me.SuspendLayout()
        '
        'g1Cancel
        '
        Me.g1Cancel.Location = New System.Drawing.Point(395, 126)
        Me.g1Cancel.Name = "g1Cancel"
        Me.g1Cancel.Size = New System.Drawing.Size(88, 24)
        Me.g1Cancel.TabIndex = 48
        Me.g1Cancel.Text = "Cancel"
        '
        'g1OK
        '
        Me.g1OK.Location = New System.Drawing.Point(299, 126)
        Me.g1OK.Name = "g1OK"
        Me.g1OK.Size = New System.Drawing.Size(88, 24)
        Me.g1OK.TabIndex = 47
        Me.g1OK.Text = "OK"
        '
        'g1Delete
        '
        Me.g1Delete.Location = New System.Drawing.Point(203, 126)
        Me.g1Delete.Name = "g1Delete"
        Me.g1Delete.Size = New System.Drawing.Size(88, 24)
        Me.g1Delete.TabIndex = 46
        Me.g1Delete.Text = "Delete"
        '
        'g1Edit
        '
        Me.g1Edit.Location = New System.Drawing.Point(99, 126)
        Me.g1Edit.Name = "g1Edit"
        Me.g1Edit.Size = New System.Drawing.Size(88, 24)
        Me.g1Edit.TabIndex = 45
        Me.g1Edit.Text = "Edit"
        '
        'g1Insert
        '
        Me.g1Insert.Location = New System.Drawing.Point(3, 126)
        Me.g1Insert.Name = "g1Insert"
        Me.g1Insert.Size = New System.Drawing.Size(88, 24)
        Me.g1Insert.TabIndex = 44
        Me.g1Insert.Text = "Insert"
        '
        'DataGrid1
        '
        Me.DataGrid1.AllowSorting = False
        Me.DataGrid1.BackgroundColor = System.Drawing.SystemColors.Control
        Me.DataGrid1.DataMember = ""
        Me.DataGrid1.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.DataGrid1.HeaderForeColor = System.Drawing.SystemColors.ControlText
        Me.DataGrid1.Location = New System.Drawing.Point(3, 2)
        Me.DataGrid1.Name = "DataGrid1"
        Me.DataGrid1.Size = New System.Drawing.Size(784, 123)
        Me.DataGrid1.TabIndex = 43
        '
        'TabControl1
        '
        Me.TabControl1.Controls.Add(Me.TabPage1)
        Me.TabControl1.Controls.Add(Me.TabPage2)
        Me.TabControl1.Location = New System.Drawing.Point(7, 156)
        Me.TabControl1.Name = "TabControl1"
        Me.TabControl1.SelectedIndex = 0
        Me.TabControl1.Size = New System.Drawing.Size(776, 384)
        Me.TabControl1.TabIndex = 49
        '
        'TabPage1
        '
        Me.TabPage1.BackColor = System.Drawing.SystemColors.Control
        Me.TabPage1.Controls.Add(Me.TabControl2)
        Me.TabPage1.Controls.Add(Me.Combo2)
        Me.TabPage1.Controls.Add(Me.Combo1)
        Me.TabPage1.Controls.Add(Me.Text6)
        Me.TabPage1.Controls.Add(Me.Text5)
        Me.TabPage1.Controls.Add(Me.Text1)
        Me.TabPage1.Controls.Add(Me.Text4)
        Me.TabPage1.Controls.Add(Me.Text3)
        Me.TabPage1.Controls.Add(Me.Text2)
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
        Me.TabPage1.Size = New System.Drawing.Size(768, 358)
        Me.TabPage1.TabIndex = 0
        Me.TabPage1.Text = "Methods and Results"
        '
        'TabControl2
        '
        Me.TabControl2.Controls.Add(Me.TabPage3)
        Me.TabControl2.Controls.Add(Me.TabPage4)
        Me.TabControl2.Controls.Add(Me.TabPage5)
        Me.TabControl2.Controls.Add(Me.TabPage6)
        Me.TabControl2.Controls.Add(Me.TabPage7)
        Me.TabControl2.Controls.Add(Me.TabPage8)
        Me.TabControl2.Controls.Add(Me.TabPage9)
        Me.TabControl2.Controls.Add(Me.TabPage10)
        Me.TabControl2.Location = New System.Drawing.Point(14, 145)
        Me.TabControl2.Name = "TabControl2"
        Me.TabControl2.SelectedIndex = 0
        Me.TabControl2.Size = New System.Drawing.Size(751, 178)
        Me.TabControl2.TabIndex = 17
        '
        'TabPage3
        '
        Me.TabPage3.BackColor = System.Drawing.SystemColors.Control
        Me.TabPage3.Controls.Add(Me.pf2p1Edit1)
        Me.TabPage3.Location = New System.Drawing.Point(4, 22)
        Me.TabPage3.Name = "TabPage3"
        Me.TabPage3.Padding = New System.Windows.Forms.Padding(3)
        Me.TabPage3.Size = New System.Drawing.Size(743, 152)
        Me.TabPage3.TabIndex = 0
        Me.TabPage3.Text = "Stategy"
        '
        'pf2p1Edit1
        '
        Me.pf2p1Edit1.AcceptsReturn = True
        Me.pf2p1Edit1.AcceptsTab = True
        Me.pf2p1Edit1.Location = New System.Drawing.Point(6, 8)
        Me.pf2p1Edit1.Multiline = True
        Me.pf2p1Edit1.Name = "pf2p1Edit1"
        Me.pf2p1Edit1.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.pf2p1Edit1.Size = New System.Drawing.Size(731, 143)
        Me.pf2p1Edit1.TabIndex = 0
        '
        'TabPage4
        '
        Me.TabPage4.BackColor = System.Drawing.SystemColors.Control
        Me.TabPage4.Controls.Add(Me.pf2p2Edit1)
        Me.TabPage4.Location = New System.Drawing.Point(4, 22)
        Me.TabPage4.Name = "TabPage4"
        Me.TabPage4.Padding = New System.Windows.Forms.Padding(3)
        Me.TabPage4.Size = New System.Drawing.Size(743, 152)
        Me.TabPage4.TabIndex = 1
        Me.TabPage4.Text = "Page2"
        '
        'pf2p2Edit1
        '
        Me.pf2p2Edit1.AcceptsReturn = True
        Me.pf2p2Edit1.AcceptsTab = True
        Me.pf2p2Edit1.Location = New System.Drawing.Point(6, 5)
        Me.pf2p2Edit1.Multiline = True
        Me.pf2p2Edit1.Name = "pf2p2Edit1"
        Me.pf2p2Edit1.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.pf2p2Edit1.Size = New System.Drawing.Size(731, 143)
        Me.pf2p2Edit1.TabIndex = 1
        '
        'TabPage5
        '
        Me.TabPage5.BackColor = System.Drawing.SystemColors.Control
        Me.TabPage5.Controls.Add(Me.pf2p3Edit1)
        Me.TabPage5.Location = New System.Drawing.Point(4, 22)
        Me.TabPage5.Name = "TabPage5"
        Me.TabPage5.Size = New System.Drawing.Size(743, 152)
        Me.TabPage5.TabIndex = 2
        Me.TabPage5.Text = "Page3"
        '
        'pf2p3Edit1
        '
        Me.pf2p3Edit1.AcceptsReturn = True
        Me.pf2p3Edit1.AcceptsTab = True
        Me.pf2p3Edit1.Location = New System.Drawing.Point(6, 5)
        Me.pf2p3Edit1.Multiline = True
        Me.pf2p3Edit1.Name = "pf2p3Edit1"
        Me.pf2p3Edit1.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.pf2p3Edit1.Size = New System.Drawing.Size(731, 143)
        Me.pf2p3Edit1.TabIndex = 1
        '
        'TabPage6
        '
        Me.TabPage6.BackColor = System.Drawing.SystemColors.Control
        Me.TabPage6.Controls.Add(Me.pf2p4Edit1)
        Me.TabPage6.Location = New System.Drawing.Point(4, 22)
        Me.TabPage6.Name = "TabPage6"
        Me.TabPage6.Size = New System.Drawing.Size(743, 152)
        Me.TabPage6.TabIndex = 3
        Me.TabPage6.Text = "Page4"
        '
        'pf2p4Edit1
        '
        Me.pf2p4Edit1.AcceptsReturn = True
        Me.pf2p4Edit1.AcceptsTab = True
        Me.pf2p4Edit1.Location = New System.Drawing.Point(6, 5)
        Me.pf2p4Edit1.Multiline = True
        Me.pf2p4Edit1.Name = "pf2p4Edit1"
        Me.pf2p4Edit1.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.pf2p4Edit1.Size = New System.Drawing.Size(731, 143)
        Me.pf2p4Edit1.TabIndex = 1
        '
        'TabPage7
        '
        Me.TabPage7.BackColor = System.Drawing.SystemColors.Control
        Me.TabPage7.Controls.Add(Me.pf2p5Edit1)
        Me.TabPage7.Location = New System.Drawing.Point(4, 22)
        Me.TabPage7.Name = "TabPage7"
        Me.TabPage7.Size = New System.Drawing.Size(743, 152)
        Me.TabPage7.TabIndex = 4
        Me.TabPage7.Text = "Page5"
        '
        'pf2p5Edit1
        '
        Me.pf2p5Edit1.AcceptsReturn = True
        Me.pf2p5Edit1.AcceptsTab = True
        Me.pf2p5Edit1.Location = New System.Drawing.Point(6, 5)
        Me.pf2p5Edit1.Multiline = True
        Me.pf2p5Edit1.Name = "pf2p5Edit1"
        Me.pf2p5Edit1.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.pf2p5Edit1.Size = New System.Drawing.Size(731, 143)
        Me.pf2p5Edit1.TabIndex = 1
        '
        'TabPage8
        '
        Me.TabPage8.BackColor = System.Drawing.SystemColors.Control
        Me.TabPage8.Controls.Add(Me.pf2p6Edit1)
        Me.TabPage8.Location = New System.Drawing.Point(4, 22)
        Me.TabPage8.Name = "TabPage8"
        Me.TabPage8.Size = New System.Drawing.Size(743, 152)
        Me.TabPage8.TabIndex = 5
        Me.TabPage8.Text = "Page6"
        '
        'pf2p6Edit1
        '
        Me.pf2p6Edit1.AcceptsReturn = True
        Me.pf2p6Edit1.AcceptsTab = True
        Me.pf2p6Edit1.Location = New System.Drawing.Point(6, 5)
        Me.pf2p6Edit1.Multiline = True
        Me.pf2p6Edit1.Name = "pf2p6Edit1"
        Me.pf2p6Edit1.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.pf2p6Edit1.Size = New System.Drawing.Size(731, 143)
        Me.pf2p6Edit1.TabIndex = 1
        '
        'TabPage9
        '
        Me.TabPage9.BackColor = System.Drawing.SystemColors.Control
        Me.TabPage9.Controls.Add(Me.pf2p7Edit1)
        Me.TabPage9.Location = New System.Drawing.Point(4, 22)
        Me.TabPage9.Name = "TabPage9"
        Me.TabPage9.Size = New System.Drawing.Size(743, 152)
        Me.TabPage9.TabIndex = 6
        Me.TabPage9.Text = "Page7"
        '
        'pf2p7Edit1
        '
        Me.pf2p7Edit1.AcceptsReturn = True
        Me.pf2p7Edit1.AcceptsTab = True
        Me.pf2p7Edit1.Location = New System.Drawing.Point(6, 5)
        Me.pf2p7Edit1.Multiline = True
        Me.pf2p7Edit1.Name = "pf2p7Edit1"
        Me.pf2p7Edit1.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.pf2p7Edit1.Size = New System.Drawing.Size(731, 143)
        Me.pf2p7Edit1.TabIndex = 2
        '
        'TabPage10
        '
        Me.TabPage10.BackColor = System.Drawing.SystemColors.Control
        Me.TabPage10.Controls.Add(Me.pf2p8Edit1)
        Me.TabPage10.Location = New System.Drawing.Point(4, 22)
        Me.TabPage10.Name = "TabPage10"
        Me.TabPage10.Size = New System.Drawing.Size(743, 152)
        Me.TabPage10.TabIndex = 7
        Me.TabPage10.Text = "Page8"
        '
        'pf2p8Edit1
        '
        Me.pf2p8Edit1.AcceptsReturn = True
        Me.pf2p8Edit1.AcceptsTab = True
        Me.pf2p8Edit1.Location = New System.Drawing.Point(6, 5)
        Me.pf2p8Edit1.Multiline = True
        Me.pf2p8Edit1.Name = "pf2p8Edit1"
        Me.pf2p8Edit1.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.pf2p8Edit1.Size = New System.Drawing.Size(731, 143)
        Me.pf2p8Edit1.TabIndex = 2
        '
        'Combo2
        '
        Me.Combo2.FormattingEnabled = True
        Me.Combo2.Location = New System.Drawing.Point(343, 97)
        Me.Combo2.Name = "Combo2"
        Me.Combo2.Size = New System.Drawing.Size(176, 21)
        Me.Combo2.TabIndex = 15
        '
        'Combo1
        '
        Me.Combo1.FormattingEnabled = True
        Me.Combo1.Location = New System.Drawing.Point(429, 6)
        Me.Combo1.Name = "Combo1"
        Me.Combo1.Size = New System.Drawing.Size(327, 21)
        Me.Combo1.TabIndex = 14
        '
        'Text6
        '
        Me.Text6.Location = New System.Drawing.Point(291, 97)
        Me.Text6.Name = "Text6"
        Me.Text6.Size = New System.Drawing.Size(46, 20)
        Me.Text6.TabIndex = 13
        '
        'Text5
        '
        Me.Text5.Location = New System.Drawing.Point(176, 97)
        Me.Text5.Name = "Text5"
        Me.Text5.Size = New System.Drawing.Size(46, 20)
        Me.Text5.TabIndex = 12
        '
        'Text1
        '
        Me.Text1.Location = New System.Drawing.Point(70, 75)
        Me.Text1.MaxLength = 85
        Me.Text1.Name = "Text1"
        Me.Text1.Size = New System.Drawing.Size(305, 20)
        Me.Text1.TabIndex = 11
        '
        'Text4
        '
        Me.Text4.Location = New System.Drawing.Point(70, 52)
        Me.Text4.MaxLength = 85
        Me.Text4.Name = "Text4"
        Me.Text4.Size = New System.Drawing.Size(305, 20)
        Me.Text4.TabIndex = 10
        '
        'Text3
        '
        Me.Text3.Location = New System.Drawing.Point(70, 29)
        Me.Text3.MaxLength = 100
        Me.Text3.Name = "Text3"
        Me.Text3.Size = New System.Drawing.Size(305, 20)
        Me.Text3.TabIndex = 9
        '
        'Text2
        '
        Me.Text2.Location = New System.Drawing.Point(70, 6)
        Me.Text2.Name = "Text2"
        Me.Text2.Size = New System.Drawing.Size(305, 20)
        Me.Text2.TabIndex = 8
        '
        'Label8
        '
        Me.Label8.AutoSize = True
        Me.Label8.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label8.Location = New System.Drawing.Point(231, 101)
        Me.Label8.Name = "Label8"
        Me.Label8.Size = New System.Drawing.Size(53, 13)
        Me.Label8.TabIndex = 7
        Me.Label8.Text = "of the last"
        Me.Label8.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label7
        '
        Me.Label7.AutoSize = True
        Me.Label7.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label7.Location = New System.Drawing.Point(11, 123)
        Me.Label7.Name = "Label7"
        Me.Label7.Size = New System.Drawing.Size(49, 13)
        Me.Label7.TabIndex = 6
        Me.Label7.Text = "Strategy:"
        Me.Label7.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label6
        '
        Me.Label6.AutoSize = True
        Me.Label6.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label6.Location = New System.Drawing.Point(11, 101)
        Me.Label6.Name = "Label6"
        Me.Label6.Size = New System.Drawing.Size(150, 13)
        Me.Label6.TabIndex = 5
        Me.Label6.Text = "Meets criteria at target step for"
        Me.Label6.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label5
        '
        Me.Label5.AutoSize = True
        Me.Label5.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label5.Location = New System.Drawing.Point(11, 79)
        Me.Label5.Name = "Label5"
        Me.Label5.Size = New System.Drawing.Size(39, 13)
        Me.Label5.TabIndex = 4
        Me.Label5.Text = "Criteria"
        Me.Label5.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label4
        '
        Me.Label4.AutoSize = True
        Me.Label4.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label4.Location = New System.Drawing.Point(11, 56)
        Me.Label4.Name = "Label4"
        Me.Label4.Size = New System.Drawing.Size(49, 13)
        Me.Label4.TabIndex = 3
        Me.Label4.Text = "Behavior"
        Me.Label4.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label3
        '
        Me.Label3.AutoSize = True
        Me.Label3.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label3.Location = New System.Drawing.Point(11, 33)
        Me.Label3.Name = "Label3"
        Me.Label3.Size = New System.Drawing.Size(51, 13)
        Me.Label3.TabIndex = 2
        Me.Label3.Text = "Condition"
        Me.Label3.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label2
        '
        Me.Label2.AutoSize = True
        Me.Label2.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label2.Location = New System.Drawing.Point(383, 10)
        Me.Label2.Name = "Label2"
        Me.Label2.Size = New System.Drawing.Size(43, 13)
        Me.Label2.TabIndex = 1
        Me.Label2.Text = "Domain"
        Me.Label2.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label1
        '
        Me.Label1.AutoSize = True
        Me.Label1.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label1.Location = New System.Drawing.Point(11, 10)
        Me.Label1.Name = "Label1"
        Me.Label1.Size = New System.Drawing.Size(53, 13)
        Me.Label1.TabIndex = 0
        Me.Label1.Text = "Keywords"
        Me.Label1.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'TabPage2
        '
        Me.TabPage2.BackColor = System.Drawing.SystemColors.Control
        Me.TabPage2.Controls.Add(Me.pf1_p2_label10)
        Me.TabPage2.Controls.Add(Me.pf1_p2_label3)
        Me.TabPage2.Controls.Add(Me.pf1_p2_OptionGroup2)
        Me.TabPage2.Controls.Add(Me.pf1_p2_OptionGroup3)
        Me.TabPage2.Controls.Add(Me.pf1_p2_OptionGroup1)
        Me.TabPage2.Controls.Add(Me.pf1_p2_Edit2)
        Me.TabPage2.Controls.Add(Me.pf1_p2_label9)
        Me.TabPage2.Controls.Add(Me.pf1_p2_label8)
        Me.TabPage2.Controls.Add(Me.pf1_p2_label7)
        Me.TabPage2.Controls.Add(Me.pf1_p2_Text1)
        Me.TabPage2.Controls.Add(Me.pf1_p2_OptionGroup4)
        Me.TabPage2.Controls.Add(Me.pf1_p2_Edit1)
        Me.TabPage2.Location = New System.Drawing.Point(4, 22)
        Me.TabPage2.Name = "TabPage2"
        Me.TabPage2.Padding = New System.Windows.Forms.Padding(3)
        Me.TabPage2.Size = New System.Drawing.Size(768, 358)
        Me.TabPage2.TabIndex = 1
        Me.TabPage2.Text = "Progress Measurement"
        '
        'pf1_p2_label10
        '
        Me.pf1_p2_label10.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.pf1_p2_label10.Location = New System.Drawing.Point(8, 255)
        Me.pf1_p2_label10.Name = "pf1_p2_label10"
        Me.pf1_p2_label10.Size = New System.Drawing.Size(344, 24)
        Me.pf1_p2_label10.TabIndex = 36
        Me.pf1_p2_label10.Text = "Behavior to be counted"
        Me.pf1_p2_label10.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'pf1_p2_label3
        '
        Me.pf1_p2_label3.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.pf1_p2_label3.Location = New System.Drawing.Point(8, 103)
        Me.pf1_p2_label3.Name = "pf1_p2_label3"
        Me.pf1_p2_label3.Size = New System.Drawing.Size(344, 24)
        Me.pf1_p2_label3.TabIndex = 35
        Me.pf1_p2_label3.Text = "Behavior to be counted"
        Me.pf1_p2_label3.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'pf1_p2_OptionGroup2
        '
        Me.pf1_p2_OptionGroup2.Controls.Add(Me.pf1_p2_og2_Option2)
        Me.pf1_p2_OptionGroup2.Controls.Add(Me.pf1_p2_og2_Option1)
        Me.pf1_p2_OptionGroup2.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.pf1_p2_OptionGroup2.ForeColor = System.Drawing.Color.Black
        Me.pf1_p2_OptionGroup2.Location = New System.Drawing.Point(408, 7)
        Me.pf1_p2_OptionGroup2.Name = "pf1_p2_OptionGroup2"
        Me.pf1_p2_OptionGroup2.Size = New System.Drawing.Size(352, 88)
        Me.pf1_p2_OptionGroup2.TabIndex = 34
        Me.pf1_p2_OptionGroup2.TabStop = False
        Me.pf1_p2_OptionGroup2.Text = "Base Progress on:"
        '
        'pf1_p2_og2_Option2
        '
        Me.pf1_p2_og2_Option2.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.pf1_p2_og2_Option2.Location = New System.Drawing.Point(11, 47)
        Me.pf1_p2_og2_Option2.Name = "pf1_p2_og2_Option2"
        Me.pf1_p2_og2_Option2.Size = New System.Drawing.Size(333, 24)
        Me.pf1_p2_og2_Option2.TabIndex = 15
        Me.pf1_p2_og2_Option2.Text = "Level of assistance provided"
        '
        'pf1_p2_og2_Option1
        '
        Me.pf1_p2_og2_Option1.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.pf1_p2_og2_Option1.Location = New System.Drawing.Point(11, 23)
        Me.pf1_p2_og2_Option1.Name = "pf1_p2_og2_Option1"
        Me.pf1_p2_og2_Option1.Size = New System.Drawing.Size(333, 24)
        Me.pf1_p2_og2_Option1.TabIndex = 14
        Me.pf1_p2_og2_Option1.Text = "Independent or not"
        '
        'pf1_p2_OptionGroup3
        '
        Me.pf1_p2_OptionGroup3.Controls.Add(Me.pf1_p2_og3_Option3)
        Me.pf1_p2_OptionGroup3.Controls.Add(Me.pf1_p2_og3_Option2)
        Me.pf1_p2_OptionGroup3.Controls.Add(Me.pf1_p2_og3_Option1)
        Me.pf1_p2_OptionGroup3.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.pf1_p2_OptionGroup3.ForeColor = System.Drawing.Color.Black
        Me.pf1_p2_OptionGroup3.Location = New System.Drawing.Point(8, 247)
        Me.pf1_p2_OptionGroup3.Name = "pf1_p2_OptionGroup3"
        Me.pf1_p2_OptionGroup3.Size = New System.Drawing.Size(728, 104)
        Me.pf1_p2_OptionGroup3.TabIndex = 32
        Me.pf1_p2_OptionGroup3.TabStop = False
        Me.pf1_p2_OptionGroup3.Text = "Work On:"
        '
        'pf1_p2_og3_Option3
        '
        Me.pf1_p2_og3_Option3.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.pf1_p2_og3_Option3.Location = New System.Drawing.Point(10, 76)
        Me.pf1_p2_og3_Option3.Name = "pf1_p2_og3_Option3"
        Me.pf1_p2_og3_Option3.Size = New System.Drawing.Size(552, 24)
        Me.pf1_p2_og3_Option3.TabIndex = 14
        Me.pf1_p2_og3_Option3.Text = "The last part first, adding a part as each is learned (Backward Chaining)"
        '
        'pf1_p2_og3_Option2
        '
        Me.pf1_p2_og3_Option2.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.pf1_p2_og3_Option2.Location = New System.Drawing.Point(10, 48)
        Me.pf1_p2_og3_Option2.Name = "pf1_p2_og3_Option2"
        Me.pf1_p2_og3_Option2.Size = New System.Drawing.Size(552, 24)
        Me.pf1_p2_og3_Option2.TabIndex = 13
        Me.pf1_p2_og3_Option2.Text = "The first part first, adding a part as each is learned (Forward Chaining)"
        '
        'pf1_p2_og3_Option1
        '
        Me.pf1_p2_og3_Option1.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.pf1_p2_og3_Option1.Location = New System.Drawing.Point(10, 20)
        Me.pf1_p2_og3_Option1.Name = "pf1_p2_og3_Option1"
        Me.pf1_p2_og3_Option1.Size = New System.Drawing.Size(400, 24)
        Me.pf1_p2_og3_Option1.TabIndex = 12
        Me.pf1_p2_og3_Option1.Text = "Each part of the task each time (Total Task)"
        '
        'pf1_p2_OptionGroup1
        '
        Me.pf1_p2_OptionGroup1.Controls.Add(Me.pf1_p2_og1_Option2)
        Me.pf1_p2_OptionGroup1.Controls.Add(Me.pf1_p2_og1_Option1)
        Me.pf1_p2_OptionGroup1.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.pf1_p2_OptionGroup1.ForeColor = System.Drawing.SystemColors.ControlText
        Me.pf1_p2_OptionGroup1.Location = New System.Drawing.Point(8, 7)
        Me.pf1_p2_OptionGroup1.Name = "pf1_p2_OptionGroup1"
        Me.pf1_p2_OptionGroup1.Size = New System.Drawing.Size(392, 88)
        Me.pf1_p2_OptionGroup1.TabIndex = 31
        Me.pf1_p2_OptionGroup1.TabStop = False
        Me.pf1_p2_OptionGroup1.Text = "Measure of progress:"
        '
        'pf1_p2_og1_Option2
        '
        Me.pf1_p2_og1_Option2.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.pf1_p2_og1_Option2.Location = New System.Drawing.Point(10, 46)
        Me.pf1_p2_og1_Option2.Name = "pf1_p2_og1_Option2"
        Me.pf1_p2_og1_Option2.Size = New System.Drawing.Size(374, 24)
        Me.pf1_p2_og1_Option2.TabIndex = 10
        Me.pf1_p2_og1_Option2.Text = "Performance of parts of a task"
        '
        'pf1_p2_og1_Option1
        '
        Me.pf1_p2_og1_Option1.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.pf1_p2_og1_Option1.Location = New System.Drawing.Point(10, 22)
        Me.pf1_p2_og1_Option1.Name = "pf1_p2_og1_Option1"
        Me.pf1_p2_og1_Option1.Size = New System.Drawing.Size(374, 24)
        Me.pf1_p2_og1_Option1.TabIndex = 9
        Me.pf1_p2_og1_Option1.Text = "Number of instances (or other numeric measure)"
        '
        'pf1_p2_Edit2
        '
        Me.pf1_p2_Edit2.AcceptsReturn = True
        Me.pf1_p2_Edit2.AcceptsTab = True
        Me.pf1_p2_Edit2.BackColor = System.Drawing.SystemColors.Window
        Me.pf1_p2_Edit2.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.pf1_p2_Edit2.Location = New System.Drawing.Point(424, 167)
        Me.pf1_p2_Edit2.Multiline = True
        Me.pf1_p2_Edit2.Name = "pf1_p2_Edit2"
        Me.pf1_p2_Edit2.Size = New System.Drawing.Size(336, 80)
        Me.pf1_p2_Edit2.TabIndex = 29
        Me.pf1_p2_Edit2.Text = "pf1_p2_Edit2"
        '
        'pf1_p2_label9
        '
        Me.pf1_p2_label9.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.pf1_p2_label9.Location = New System.Drawing.Point(416, 133)
        Me.pf1_p2_label9.Name = "pf1_p2_label9"
        Me.pf1_p2_label9.Size = New System.Drawing.Size(336, 24)
        Me.pf1_p2_label9.TabIndex = 28
        Me.pf1_p2_label9.Text = "least to most independent"
        Me.pf1_p2_label9.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'pf1_p2_label8
        '
        Me.pf1_p2_label8.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.pf1_p2_label8.Location = New System.Drawing.Point(416, 103)
        Me.pf1_p2_label8.Name = "pf1_p2_label8"
        Me.pf1_p2_label8.Size = New System.Drawing.Size(336, 24)
        Me.pf1_p2_label8.TabIndex = 27
        Me.pf1_p2_label8.Text = "List assistance levels below,"
        Me.pf1_p2_label8.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'pf1_p2_label7
        '
        Me.pf1_p2_label7.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.pf1_p2_label7.Location = New System.Drawing.Point(8, 103)
        Me.pf1_p2_label7.Name = "pf1_p2_label7"
        Me.pf1_p2_label7.Size = New System.Drawing.Size(344, 24)
        Me.pf1_p2_label7.TabIndex = 26
        Me.pf1_p2_label7.Text = "List parts of task below, one per line"
        Me.pf1_p2_label7.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'pf1_p2_Text1
        '
        Me.pf1_p2_Text1.BackColor = System.Drawing.SystemColors.Window
        Me.pf1_p2_Text1.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.pf1_p2_Text1.Location = New System.Drawing.Point(9, 127)
        Me.pf1_p2_Text1.Name = "pf1_p2_Text1"
        Me.pf1_p2_Text1.Size = New System.Drawing.Size(384, 20)
        Me.pf1_p2_Text1.TabIndex = 30
        Me.pf1_p2_Text1.Text = "pf1_p2_Text1"
        '
        'pf1_p2_OptionGroup4
        '
        Me.pf1_p2_OptionGroup4.Controls.Add(Me.pf1_p2_og4_Option1)
        Me.pf1_p2_OptionGroup4.Controls.Add(Me.Label10)
        Me.pf1_p2_OptionGroup4.Controls.Add(Me.pf1_p2_og4_Option2)
        Me.pf1_p2_OptionGroup4.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.pf1_p2_OptionGroup4.ForeColor = System.Drawing.Color.Black
        Me.pf1_p2_OptionGroup4.Location = New System.Drawing.Point(8, 159)
        Me.pf1_p2_OptionGroup4.Name = "pf1_p2_OptionGroup4"
        Me.pf1_p2_OptionGroup4.Size = New System.Drawing.Size(392, 80)
        Me.pf1_p2_OptionGroup4.TabIndex = 33
        Me.pf1_p2_OptionGroup4.TabStop = False
        Me.pf1_p2_OptionGroup4.Text = "We want the number of instances to"
        '
        'pf1_p2_og4_Option1
        '
        Me.pf1_p2_og4_Option1.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.pf1_p2_og4_Option1.Location = New System.Drawing.Point(10, 20)
        Me.pf1_p2_og4_Option1.Name = "pf1_p2_og4_Option1"
        Me.pf1_p2_og4_Option1.Size = New System.Drawing.Size(336, 24)
        Me.pf1_p2_og4_Option1.TabIndex = 18
        Me.pf1_p2_og4_Option1.Text = "Increase"
        '
        'Label10
        '
        Me.Label10.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label10.Location = New System.Drawing.Point(48, 24)
        Me.Label10.Name = "Label10"
        Me.Label10.Size = New System.Drawing.Size(344, 24)
        Me.Label10.TabIndex = 24
        Me.Label10.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'pf1_p2_og4_Option2
        '
        Me.pf1_p2_og4_Option2.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.pf1_p2_og4_Option2.Location = New System.Drawing.Point(10, 44)
        Me.pf1_p2_og4_Option2.Name = "pf1_p2_og4_Option2"
        Me.pf1_p2_og4_Option2.Size = New System.Drawing.Size(336, 24)
        Me.pf1_p2_og4_Option2.TabIndex = 19
        Me.pf1_p2_og4_Option2.Text = "Decrease"
        '
        'pf1_p2_Edit1
        '
        Me.pf1_p2_Edit1.AcceptsReturn = True
        Me.pf1_p2_Edit1.AcceptsTab = True
        Me.pf1_p2_Edit1.BackColor = System.Drawing.SystemColors.Window
        Me.pf1_p2_Edit1.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.pf1_p2_Edit1.Location = New System.Drawing.Point(9, 127)
        Me.pf1_p2_Edit1.Multiline = True
        Me.pf1_p2_Edit1.Name = "pf1_p2_Edit1"
        Me.pf1_p2_Edit1.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.pf1_p2_Edit1.Size = New System.Drawing.Size(392, 120)
        Me.pf1_p2_Edit1.TabIndex = 37
        '
        'Label9
        '
        Me.Label9.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label9.Location = New System.Drawing.Point(48, 24)
        Me.Label9.Name = "Label9"
        Me.Label9.Size = New System.Drawing.Size(344, 24)
        Me.Label9.TabIndex = 24
        Me.Label9.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'g1Options
        '
        Me.g1Options.Location = New System.Drawing.Point(489, 126)
        Me.g1Options.Name = "g1Options"
        Me.g1Options.Size = New System.Drawing.Size(88, 24)
        Me.g1Options.TabIndex = 50
        Me.g1Options.Text = "Select"
        '
        'g1Custom
        '
        Me.g1Custom.Location = New System.Drawing.Point(583, 126)
        Me.g1Custom.Name = "g1Custom"
        Me.g1Custom.Size = New System.Drawing.Size(88, 24)
        Me.g1Custom.TabIndex = 51
        Me.g1Custom.Text = "Custom"
        '
        'ProgLib
        '
        Me.AutoScaleBaseSize = New System.Drawing.Size(5, 13)
        Me.ClientSize = New System.Drawing.Size(792, 566)
        Me.Controls.Add(Me.g1Custom)
        Me.Controls.Add(Me.g1Options)
        Me.Controls.Add(Me.TabControl1)
        Me.Controls.Add(Me.g1Cancel)
        Me.Controls.Add(Me.g1OK)
        Me.Controls.Add(Me.g1Delete)
        Me.Controls.Add(Me.g1Edit)
        Me.Controls.Add(Me.g1Insert)
        Me.Controls.Add(Me.DataGrid1)
        Me.Icon = CType(resources.GetObject("$this.Icon"), System.Drawing.Icon)
        Me.Name = "ProgLib"
        Me.Text = "Program Library"
        Me.Controls.SetChildIndex(Me.btnOK, 0)
        Me.Controls.SetChildIndex(Me.btnCancel, 0)
        Me.Controls.SetChildIndex(Me.btnApply, 0)
        Me.Controls.SetChildIndex(Me.btnSpellChkr, 0)
        Me.Controls.SetChildIndex(Me.DataGrid1, 0)
        Me.Controls.SetChildIndex(Me.g1Insert, 0)
        Me.Controls.SetChildIndex(Me.g1Edit, 0)
        Me.Controls.SetChildIndex(Me.g1Delete, 0)
        Me.Controls.SetChildIndex(Me.g1OK, 0)
        Me.Controls.SetChildIndex(Me.g1Cancel, 0)
        Me.Controls.SetChildIndex(Me.TabControl1, 0)
        Me.Controls.SetChildIndex(Me.g1Options, 0)
        Me.Controls.SetChildIndex(Me.g1Custom, 0)
        CType(Me.DataGrid1, System.ComponentModel.ISupportInitialize).EndInit()
        Me.TabControl1.ResumeLayout(False)
        Me.TabPage1.ResumeLayout(False)
        Me.TabPage1.PerformLayout()
        Me.TabControl2.ResumeLayout(False)
        Me.TabPage3.ResumeLayout(False)
        Me.TabPage3.PerformLayout()
        Me.TabPage4.ResumeLayout(False)
        Me.TabPage4.PerformLayout()
        Me.TabPage5.ResumeLayout(False)
        Me.TabPage5.PerformLayout()
        Me.TabPage6.ResumeLayout(False)
        Me.TabPage6.PerformLayout()
        Me.TabPage7.ResumeLayout(False)
        Me.TabPage7.PerformLayout()
        Me.TabPage8.ResumeLayout(False)
        Me.TabPage8.PerformLayout()
        Me.TabPage9.ResumeLayout(False)
        Me.TabPage9.PerformLayout()
        Me.TabPage10.ResumeLayout(False)
        Me.TabPage10.PerformLayout()
        Me.TabPage2.ResumeLayout(False)
        Me.TabPage2.PerformLayout()
        Me.pf1_p2_OptionGroup2.ResumeLayout(False)
        Me.pf1_p2_OptionGroup3.ResumeLayout(False)
        Me.pf1_p2_OptionGroup1.ResumeLayout(False)
        Me.pf1_p2_OptionGroup4.ResumeLayout(False)
        Me.ResumeLayout(False)

    End Sub
    Friend WithEvents g1Options As System.Windows.Forms.Button
    Friend WithEvents g1Custom As System.Windows.Forms.Button


End Class
