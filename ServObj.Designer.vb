'<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class ServObj
    Inherits PPSmain.gForm

    '    'Form overrides dispose to clean up the component list.
    '    <System.Diagnostics.DebuggerNonUserCode()> _
    '    Protected Overrides Sub Dispose(ByVal disposing As Boolean)
    '        If disposing AndAlso components IsNot Nothing Then
    '            components.Dispose()
    '        End If
    '        MyBase.Dispose(disposing)
    '    End Sub

    '    'Required by the Windows Form Designer
    '    Private components As System.ComponentModel.IContainer

    '    'NOTE: The following procedure is required by the Windows Form Designer
    '    'It can be modified using the Windows Form Designer.  
    '    'Do not modify it using the code editor.
    '    <System.Diagnostics.DebuggerStepThrough()> _
    '    Private Sub InitializeComponent()
    '        Me.SuspendLayout()
    '        '
    '        'ServObj
    '        '
    '        Me.ClientSize = New System.Drawing.Size(794, 568)
    '        Me.Name = "ServObj"
    '        Me.ResumeLayout(False)

    '    End Sub




    Public Sub New()
        MyBase.New()

        'This call is required by the Windows Form Designer.
        InitializeComponent()
        'cusBehaviorServObj = New cusBehaviorServObj
        'Add any initialization after the InitializeComponent() call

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
    Friend WithEvents TabControl1 As System.Windows.Forms.TabControl
    Friend WithEvents TabPage1 As System.Windows.Forms.TabPage
    Friend WithEvents TabPage2 As System.Windows.Forms.TabPage
    Friend WithEvents TabPage3 As System.Windows.Forms.TabPage
    Friend WithEvents DataGrid1 As System.Windows.Forms.DataGrid
    Friend WithEvents GroupBox1 As System.Windows.Forms.GroupBox
    Friend WithEvents Label1 As System.Windows.Forms.Label
    Friend WithEvents Label2 As System.Windows.Forms.Label
    Friend WithEvents Label3 As System.Windows.Forms.Label
    Friend WithEvents Label5 As System.Windows.Forms.Label
    Friend WithEvents Label6 As System.Windows.Forms.Label
    Friend WithEvents Label7 As System.Windows.Forms.Label
    Friend WithEvents Label8 As System.Windows.Forms.Label
    Friend WithEvents Label9 As System.Windows.Forms.Label
    Friend WithEvents Label10 As System.Windows.Forms.Label
    Friend WithEvents Label11 As System.Windows.Forms.Label
    Friend WithEvents Label12 As System.Windows.Forms.Label
    Friend WithEvents Label13 As System.Windows.Forms.Label
    Friend WithEvents Label14 As System.Windows.Forms.Label
    Friend WithEvents soNotes As HTextBox
    Friend WithEvents soText1 As HTextBox
    Friend WithEvents soText2 As HTextBox
    Friend WithEvents soReviewCheck As System.Windows.Forms.CheckBox
    Friend WithEvents soStart As System.Windows.Forms.DateTimePicker
    Friend WithEvents soTarget As System.Windows.Forms.DateTimePicker
    Friend WithEvents soCoversFrom As System.Windows.Forms.DateTimePicker
    Friend WithEvents soCoversThru As System.Windows.Forms.DateTimePicker
    Friend WithEvents soCompleted As System.Windows.Forms.DateTimePicker
    Friend WithEvents soStatus As System.Windows.Forms.ComboBox
    Friend WithEvents soResponsible As System.Windows.Forms.ComboBox
    Friend WithEvents Combo2 As System.Windows.Forms.ComboBox
    Friend WithEvents Spinner1 As System.Windows.Forms.NumericUpDown
    Friend WithEvents soDiscipline As System.Windows.Forms.ComboBox
    Friend WithEvents DataGrid2 As System.Windows.Forms.DataGrid
    Friend WithEvents p2Label6 As System.Windows.Forms.Label
    Friend WithEvents p2Label1 As System.Windows.Forms.Label
    Friend WithEvents p2Label5 As System.Windows.Forms.Label
    Friend WithEvents Label17 As System.Windows.Forms.Label
    Friend WithEvents p2Label7 As System.Windows.Forms.Label
    Friend WithEvents p2Label2 As System.Windows.Forms.Label
    Friend WithEvents p2Label3 As System.Windows.Forms.Label
    Friend WithEvents tsNoteDate As System.Windows.Forms.DateTimePicker
    Friend WithEvents tsCoversThrough As System.Windows.Forms.DateTimePicker
    Friend WithEvents tsTimeIn As System.Windows.Forms.DateTimePicker
    Friend WithEvents tsTimeOut As System.Windows.Forms.DateTimePicker
    Friend WithEvents tsUnits As System.Windows.Forms.NumericUpDown
    Friend WithEvents tsNotes As HTextBox
    'Friend WithEvents FormCancel As System.Windows.Forms.Button
    'Friend WithEvents FormOK As System.Windows.Forms.Button
    'Friend WithEvents FormApply As System.Windows.Forms.Button
    Friend WithEvents Combo3 As System.Windows.Forms.ComboBox
    Friend WithEvents g1Delete As System.Windows.Forms.Button
    Friend WithEvents g1Edit As System.Windows.Forms.Button
    Friend WithEvents g1Insert As System.Windows.Forms.Button
    Friend WithEvents g2Delete As System.Windows.Forms.Button
    Friend WithEvents g2Edit As System.Windows.Forms.Button
    Friend WithEvents g2Insert As System.Windows.Forms.Button
    Friend WithEvents check2 As System.Windows.Forms.CheckBox
    Friend WithEvents check3 As System.Windows.Forms.CheckBox
    Friend WithEvents tsWrittenBy As System.Windows.Forms.ComboBox
    Friend WithEvents soInstructions As HTextBox
    Friend WithEvents g1OK As System.Windows.Forms.Button
    Friend WithEvents g1Cancel As System.Windows.Forms.Button
    Friend WithEvents g2OK As System.Windows.Forms.Button
    Friend WithEvents g2Cancel As System.Windows.Forms.Button
    Friend WithEvents p3Check1 As System.Windows.Forms.CheckBox
    Friend WithEvents p3_Label10 As System.Windows.Forms.Label
    Friend WithEvents Label26 As System.Windows.Forms.Label
    Friend WithEvents Label25 As System.Windows.Forms.Label
    Friend WithEvents Label24 As System.Windows.Forms.Label
    Friend WithEvents Label23 As System.Windows.Forms.Label
    Friend WithEvents Label22 As System.Windows.Forms.Label
    Friend WithEvents Label21 As System.Windows.Forms.Label
    Friend WithEvents Label31 As System.Windows.Forms.Label
    Friend WithEvents Label30 As System.Windows.Forms.Label
    Friend WithEvents Label29 As System.Windows.Forms.Label
    Friend WithEvents Label28 As System.Windows.Forms.Label
    Friend WithEvents Label27 As System.Windows.Forms.Label
    Friend WithEvents p3Check2 As System.Windows.Forms.CheckBox
    Friend WithEvents Label33 As System.Windows.Forms.Label
    Friend WithEvents Label32 As System.Windows.Forms.Label
    Friend WithEvents Label38 As System.Windows.Forms.Label
    Friend WithEvents Label37 As System.Windows.Forms.Label
    Friend WithEvents Label36 As System.Windows.Forms.Label
    Friend WithEvents Label35 As System.Windows.Forms.Label
    Friend WithEvents Label34 As System.Windows.Forms.Label
    Friend WithEvents Label43 As System.Windows.Forms.Label
    Friend WithEvents Label42 As System.Windows.Forms.Label
    Friend WithEvents Label41 As System.Windows.Forms.Label
    Friend WithEvents Label40 As System.Windows.Forms.Label
    Friend WithEvents Label39 As System.Windows.Forms.Label
    Friend WithEvents subtitle_Text As PPSmain.HTextBox
    Friend WithEvents title_Text As PPSmain.HTextBox
    Friend WithEvents progloc_combo As System.Windows.Forms.ComboBox
    Friend WithEvents ru_combo As System.Windows.Forms.ComboBox
    Friend WithEvents progtype_Combo As System.Windows.Forms.ComboBox
    Friend WithEvents status_Combo As System.Windows.Forms.ComboBox
    Friend WithEvents DateTimePicker2 As System.Windows.Forms.DateTimePicker
    Friend WithEvents DateTimePicker1 As System.Windows.Forms.DateTimePicker
    Friend WithEvents combo4 As System.Windows.Forms.ComboBox
    Friend WithEvents provider_combo As System.Windows.Forms.ComboBox
    Friend WithEvents Text5 As PPSmain.HTextBox
    Friend WithEvents p3Combo1 As System.Windows.Forms.ComboBox
    Friend WithEvents Text3 As PPSmain.HTextBox
    Friend WithEvents Text12 As PPSmain.HTextBox
    Friend WithEvents Text4 As PPSmain.HTextBox
    Friend WithEvents Modi1 As PPSmain.HTextBox
    Friend WithEvents Text2 As PPSmain.HTextBox
    Friend WithEvents Text1 As PPSmain.HTextBox
    Friend WithEvents p3Combo3 As System.Windows.Forms.ComboBox
    Friend WithEvents p3Combo2 As System.Windows.Forms.ComboBox
    Friend WithEvents Text8 As PPSmain.HTextBox
    Friend WithEvents Text7 As PPSmain.HTextBox
    Friend WithEvents HTextBox1 As PPSmain.HTextBox
    Friend WithEvents CheckBox2 As System.Windows.Forms.CheckBox
    Friend WithEvents CheckBox1 As System.Windows.Forms.CheckBox
    Friend WithEvents DateTimePicker3 As System.Windows.Forms.DateTimePicker
    Friend WithEvents Label44 As System.Windows.Forms.Label
    Friend WithEvents ComboBox2 As System.Windows.Forms.ComboBox
    Friend WithEvents Label47 As System.Windows.Forms.Label
    Friend WithEvents Button2 As System.Windows.Forms.Button
    Friend WithEvents Button1 As System.Windows.Forms.Button
    Friend WithEvents TabPage4 As System.Windows.Forms.TabPage
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()
        Dim resources As System.ComponentModel.ComponentResourceManager = New System.ComponentModel.ComponentResourceManager(GetType(ServObj))
        Me.TabControl1 = New System.Windows.Forms.TabControl
        Me.TabPage1 = New System.Windows.Forms.TabPage
        Me.g1Cancel = New System.Windows.Forms.Button
        Me.g1OK = New System.Windows.Forms.Button
        Me.g1Delete = New System.Windows.Forms.Button
        Me.g1Edit = New System.Windows.Forms.Button
        Me.g1Insert = New System.Windows.Forms.Button
        Me.GroupBox1 = New System.Windows.Forms.GroupBox
        Me.soInstructions = New PPSmain.HTextBox
        Me.check3 = New System.Windows.Forms.CheckBox
        Me.check2 = New System.Windows.Forms.CheckBox
        Me.soDiscipline = New System.Windows.Forms.ComboBox
        Me.Spinner1 = New System.Windows.Forms.NumericUpDown
        Me.Combo3 = New System.Windows.Forms.ComboBox
        Me.Combo2 = New System.Windows.Forms.ComboBox
        Me.soResponsible = New System.Windows.Forms.ComboBox
        Me.soStatus = New System.Windows.Forms.ComboBox
        Me.soCompleted = New System.Windows.Forms.DateTimePicker
        Me.soCoversThru = New System.Windows.Forms.DateTimePicker
        Me.soCoversFrom = New System.Windows.Forms.DateTimePicker
        Me.soTarget = New System.Windows.Forms.DateTimePicker
        Me.soStart = New System.Windows.Forms.DateTimePicker
        Me.soReviewCheck = New System.Windows.Forms.CheckBox
        Me.soText2 = New PPSmain.HTextBox
        Me.soText1 = New PPSmain.HTextBox
        Me.soNotes = New PPSmain.HTextBox
        Me.Label14 = New System.Windows.Forms.Label
        Me.Label13 = New System.Windows.Forms.Label
        Me.Label12 = New System.Windows.Forms.Label
        Me.Label11 = New System.Windows.Forms.Label
        Me.Label10 = New System.Windows.Forms.Label
        Me.Label9 = New System.Windows.Forms.Label
        Me.Label8 = New System.Windows.Forms.Label
        Me.Label7 = New System.Windows.Forms.Label
        Me.Label6 = New System.Windows.Forms.Label
        Me.Label5 = New System.Windows.Forms.Label
        Me.Label3 = New System.Windows.Forms.Label
        Me.Label2 = New System.Windows.Forms.Label
        Me.Label1 = New System.Windows.Forms.Label
        Me.DataGrid1 = New System.Windows.Forms.DataGrid
        Me.TabPage2 = New System.Windows.Forms.TabPage
        Me.DateTimePicker6 = New System.Windows.Forms.DateTimePicker
        Me.p2Combo5 = New System.Windows.Forms.ComboBox
        Me.p2Label11 = New System.Windows.Forms.Label
        Me.p2Modi2 = New PPSmain.HTextBox
        Me.Modi_Label = New System.Windows.Forms.Label
        Me.HTextBox6 = New PPSmain.HTextBox
        Me.p2Label16 = New System.Windows.Forms.Label
        Me.p2Text7 = New PPSmain.HTextBox
        Me.p2Label15 = New System.Windows.Forms.Label
        Me.p2Check3 = New System.Windows.Forms.CheckBox
        Me.p2Label17 = New System.Windows.Forms.Label
        Me.p2Text6 = New PPSmain.HTextBox
        Me.p2Label13 = New System.Windows.Forms.Label
        Me.p2Combo1 = New System.Windows.Forms.ComboBox
        Me.p2Label10 = New System.Windows.Forms.Label
        Me.p2Combo4 = New System.Windows.Forms.ComboBox
        Me.p2Label14 = New System.Windows.Forms.Label
        Me.p2Check2 = New System.Windows.Forms.CheckBox
        Me.p2Check1 = New System.Windows.Forms.CheckBox
        Me.DateTimePicker5 = New System.Windows.Forms.DateTimePicker
        Me.p2Label9 = New System.Windows.Forms.Label
        Me.g2Cancel = New System.Windows.Forms.Button
        Me.g2OK = New System.Windows.Forms.Button
        Me.tsWrittenBy = New System.Windows.Forms.ComboBox
        Me.g2Delete = New System.Windows.Forms.Button
        Me.g2Edit = New System.Windows.Forms.Button
        Me.g2Insert = New System.Windows.Forms.Button
        Me.tsNotes = New PPSmain.HTextBox
        Me.tsUnits = New System.Windows.Forms.NumericUpDown
        Me.tsTimeOut = New System.Windows.Forms.DateTimePicker
        Me.tsTimeIn = New System.Windows.Forms.DateTimePicker
        Me.tsCoversThrough = New System.Windows.Forms.DateTimePicker
        Me.tsNoteDate = New System.Windows.Forms.DateTimePicker
        Me.p2Label3 = New System.Windows.Forms.Label
        Me.p2Label2 = New System.Windows.Forms.Label
        Me.p2Label7 = New System.Windows.Forms.Label
        Me.Label17 = New System.Windows.Forms.Label
        Me.p2Label5 = New System.Windows.Forms.Label
        Me.p2Label1 = New System.Windows.Forms.Label
        Me.p2Label6 = New System.Windows.Forms.Label
        Me.DataGrid2 = New System.Windows.Forms.DataGrid
        Me.TabPage3 = New System.Windows.Forms.TabPage
        Me.p3Check1 = New System.Windows.Forms.CheckBox
        Me.Button2 = New System.Windows.Forms.Button
        Me.Button1 = New System.Windows.Forms.Button
        Me.HTextBox1 = New PPSmain.HTextBox
        Me.p3Combo3 = New System.Windows.Forms.ComboBox
        Me.p3Combo2 = New System.Windows.Forms.ComboBox
        Me.Text8 = New PPSmain.HTextBox
        Me.Text7 = New PPSmain.HTextBox
        Me.Text5 = New PPSmain.HTextBox
        Me.p3Combo1 = New System.Windows.Forms.ComboBox
        Me.Text3 = New PPSmain.HTextBox
        Me.Text12 = New PPSmain.HTextBox
        Me.Text4 = New PPSmain.HTextBox
        Me.Modi1 = New PPSmain.HTextBox
        Me.Text2 = New PPSmain.HTextBox
        Me.Text1 = New PPSmain.HTextBox
        Me.combo4 = New System.Windows.Forms.ComboBox
        Me.provider_combo = New System.Windows.Forms.ComboBox
        Me.progloc_combo = New System.Windows.Forms.ComboBox
        Me.ru_combo = New System.Windows.Forms.ComboBox
        Me.progtype_Combo = New System.Windows.Forms.ComboBox
        Me.status_Combo = New System.Windows.Forms.ComboBox
        Me.DateTimePicker2 = New System.Windows.Forms.DateTimePicker
        Me.DateTimePicker1 = New System.Windows.Forms.DateTimePicker
        Me.subtitle_Text = New PPSmain.HTextBox
        Me.title_Text = New PPSmain.HTextBox
        Me.Label43 = New System.Windows.Forms.Label
        Me.Label42 = New System.Windows.Forms.Label
        Me.Label41 = New System.Windows.Forms.Label
        Me.Label40 = New System.Windows.Forms.Label
        Me.Label39 = New System.Windows.Forms.Label
        Me.Label38 = New System.Windows.Forms.Label
        Me.Label37 = New System.Windows.Forms.Label
        Me.Label36 = New System.Windows.Forms.Label
        Me.Label35 = New System.Windows.Forms.Label
        Me.Label34 = New System.Windows.Forms.Label
        Me.p3Check2 = New System.Windows.Forms.CheckBox
        Me.Label33 = New System.Windows.Forms.Label
        Me.Label32 = New System.Windows.Forms.Label
        Me.Label31 = New System.Windows.Forms.Label
        Me.Label30 = New System.Windows.Forms.Label
        Me.Label29 = New System.Windows.Forms.Label
        Me.Label28 = New System.Windows.Forms.Label
        Me.Label27 = New System.Windows.Forms.Label
        Me.Label26 = New System.Windows.Forms.Label
        Me.Label25 = New System.Windows.Forms.Label
        Me.Label24 = New System.Windows.Forms.Label
        Me.Label23 = New System.Windows.Forms.Label
        Me.Label22 = New System.Windows.Forms.Label
        Me.Label21 = New System.Windows.Forms.Label
        Me.p3_Label10 = New System.Windows.Forms.Label
        Me.TabControl1.SuspendLayout()
        Me.TabPage1.SuspendLayout()
        Me.GroupBox1.SuspendLayout()
        CType(Me.Spinner1, System.ComponentModel.ISupportInitialize).BeginInit()
        CType(Me.DataGrid1, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.TabPage2.SuspendLayout()
        CType(Me.tsUnits, System.ComponentModel.ISupportInitialize).BeginInit()
        CType(Me.DataGrid2, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.TabPage3.SuspendLayout()
        Me.SuspendLayout()
        '
        'TabControl1
        '
        Me.TabControl1.Controls.Add(Me.TabPage1)
        Me.TabControl1.Controls.Add(Me.TabPage2)
        Me.TabControl1.Controls.Add(Me.TabPage3)
        Me.TabControl1.Location = New System.Drawing.Point(0, 0)
        Me.TabControl1.Name = "TabControl1"
        Me.TabControl1.SelectedIndex = 0
        Me.TabControl1.Size = New System.Drawing.Size(792, 536)
        Me.TabControl1.TabIndex = 0
        '
        'TabPage1
        '
        Me.TabPage1.BackColor = System.Drawing.SystemColors.Control
        Me.TabPage1.Controls.Add(Me.g1Cancel)
        Me.TabPage1.Controls.Add(Me.g1OK)
        Me.TabPage1.Controls.Add(Me.g1Delete)
        Me.TabPage1.Controls.Add(Me.g1Edit)
        Me.TabPage1.Controls.Add(Me.g1Insert)
        Me.TabPage1.Controls.Add(Me.GroupBox1)
        Me.TabPage1.Controls.Add(Me.DataGrid1)
        Me.TabPage1.Location = New System.Drawing.Point(4, 22)
        Me.TabPage1.Name = "TabPage1"
        Me.TabPage1.Size = New System.Drawing.Size(784, 510)
        Me.TabPage1.TabIndex = 0
        Me.TabPage1.Text = "Service Objective"
        '
        'g1Cancel
        '
        Me.g1Cancel.Location = New System.Drawing.Point(392, 160)
        Me.g1Cancel.Name = "g1Cancel"
        Me.g1Cancel.Size = New System.Drawing.Size(88, 24)
        Me.g1Cancel.TabIndex = 29
        Me.g1Cancel.Text = "Cancel"
        '
        'g1OK
        '
        Me.g1OK.Location = New System.Drawing.Point(296, 160)
        Me.g1OK.Name = "g1OK"
        Me.g1OK.Size = New System.Drawing.Size(88, 24)
        Me.g1OK.TabIndex = 28
        Me.g1OK.Text = "OK"
        '
        'g1Delete
        '
        Me.g1Delete.Location = New System.Drawing.Point(208, 160)
        Me.g1Delete.Name = "g1Delete"
        Me.g1Delete.Size = New System.Drawing.Size(88, 24)
        Me.g1Delete.TabIndex = 27
        Me.g1Delete.Text = "Delete"
        '
        'g1Edit
        '
        Me.g1Edit.Location = New System.Drawing.Point(104, 160)
        Me.g1Edit.Name = "g1Edit"
        Me.g1Edit.Size = New System.Drawing.Size(88, 24)
        Me.g1Edit.TabIndex = 26
        Me.g1Edit.Text = "Edit"
        '
        'g1Insert
        '
        Me.g1Insert.Location = New System.Drawing.Point(8, 160)
        Me.g1Insert.Name = "g1Insert"
        Me.g1Insert.Size = New System.Drawing.Size(88, 24)
        Me.g1Insert.TabIndex = 25
        Me.g1Insert.Text = "Insert"
        '
        'GroupBox1
        '
        Me.GroupBox1.BackColor = System.Drawing.SystemColors.Control
        Me.GroupBox1.Controls.Add(Me.soInstructions)
        Me.GroupBox1.Controls.Add(Me.check3)
        Me.GroupBox1.Controls.Add(Me.check2)
        Me.GroupBox1.Controls.Add(Me.soDiscipline)
        Me.GroupBox1.Controls.Add(Me.Spinner1)
        Me.GroupBox1.Controls.Add(Me.Combo3)
        Me.GroupBox1.Controls.Add(Me.Combo2)
        Me.GroupBox1.Controls.Add(Me.soResponsible)
        Me.GroupBox1.Controls.Add(Me.soStatus)
        Me.GroupBox1.Controls.Add(Me.soCompleted)
        Me.GroupBox1.Controls.Add(Me.soCoversThru)
        Me.GroupBox1.Controls.Add(Me.soCoversFrom)
        Me.GroupBox1.Controls.Add(Me.soTarget)
        Me.GroupBox1.Controls.Add(Me.soStart)
        Me.GroupBox1.Controls.Add(Me.soReviewCheck)
        Me.GroupBox1.Controls.Add(Me.soText2)
        Me.GroupBox1.Controls.Add(Me.soText1)
        Me.GroupBox1.Controls.Add(Me.soNotes)
        Me.GroupBox1.Controls.Add(Me.Label14)
        Me.GroupBox1.Controls.Add(Me.Label13)
        Me.GroupBox1.Controls.Add(Me.Label12)
        Me.GroupBox1.Controls.Add(Me.Label11)
        Me.GroupBox1.Controls.Add(Me.Label10)
        Me.GroupBox1.Controls.Add(Me.Label9)
        Me.GroupBox1.Controls.Add(Me.Label8)
        Me.GroupBox1.Controls.Add(Me.Label7)
        Me.GroupBox1.Controls.Add(Me.Label6)
        Me.GroupBox1.Controls.Add(Me.Label5)
        Me.GroupBox1.Controls.Add(Me.Label3)
        Me.GroupBox1.Controls.Add(Me.Label2)
        Me.GroupBox1.Controls.Add(Me.Label1)
        Me.GroupBox1.Location = New System.Drawing.Point(6, 184)
        Me.GroupBox1.Name = "GroupBox1"
        Me.GroupBox1.Size = New System.Drawing.Size(768, 320)
        Me.GroupBox1.TabIndex = 1
        Me.GroupBox1.TabStop = False
        '
        'soInstructions
        '
        Me.soInstructions.AcceptsReturn = True
        Me.soInstructions.AcceptsTab = True
        Me.soInstructions.Location = New System.Drawing.Point(6, 168)
        Me.soInstructions.Multiline = True
        Me.soInstructions.Name = "soInstructions"
        Me.soInstructions.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.soInstructions.Size = New System.Drawing.Size(355, 144)
        Me.soInstructions.TabIndex = 34
        Me.soInstructions.Text = "soInstructions"
        '
        'check3
        '
        Me.check3.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.check3.Location = New System.Drawing.Point(160, 129)
        Me.check3.Name = "check3"
        Me.check3.Size = New System.Drawing.Size(200, 16)
        Me.check3.TabIndex = 33
        Me.check3.Text = "Require Objective Level Signoff"
        '
        'check2
        '
        Me.check2.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.check2.Location = New System.Drawing.Point(6, 129)
        Me.check2.Name = "check2"
        Me.check2.Size = New System.Drawing.Size(136, 16)
        Me.check2.TabIndex = 32
        Me.check2.Text = "Use Time Slips"
        '
        'soDiscipline
        '
        Me.soDiscipline.FormattingEnabled = True
        Me.soDiscipline.Location = New System.Drawing.Point(576, 101)
        Me.soDiscipline.Name = "soDiscipline"
        Me.soDiscipline.Size = New System.Drawing.Size(168, 21)
        Me.soDiscipline.TabIndex = 29
        Me.soDiscipline.Text = "soDiscipline"
        '
        'Spinner1
        '
        Me.Spinner1.Location = New System.Drawing.Point(248, 101)
        Me.Spinner1.Name = "Spinner1"
        Me.Spinner1.Size = New System.Drawing.Size(56, 20)
        Me.Spinner1.TabIndex = 28
        '
        'Combo3
        '
        Me.Combo3.FormattingEnabled = True
        Me.Combo3.Location = New System.Drawing.Point(312, 101)
        Me.Combo3.Name = "Combo3"
        Me.Combo3.Size = New System.Drawing.Size(168, 21)
        Me.Combo3.TabIndex = 27
        Me.Combo3.Text = "Combo3"
        '
        'Combo2
        '
        Me.Combo2.FormattingEnabled = True
        Me.Combo2.Location = New System.Drawing.Point(152, 101)
        Me.Combo2.Name = "Combo2"
        Me.Combo2.Size = New System.Drawing.Size(88, 21)
        Me.Combo2.TabIndex = 26
        Me.Combo2.Text = "Combo2"
        '
        'soResponsible
        '
        Me.soResponsible.FormattingEnabled = True
        Me.soResponsible.Location = New System.Drawing.Point(104, 72)
        Me.soResponsible.Name = "soResponsible"
        Me.soResponsible.Size = New System.Drawing.Size(168, 21)
        Me.soResponsible.TabIndex = 25
        Me.soResponsible.Text = "soResponsible"
        '
        'soStatus
        '
        Me.soStatus.FormattingEnabled = True
        Me.soStatus.Location = New System.Drawing.Point(568, 45)
        Me.soStatus.Name = "soStatus"
        Me.soStatus.Size = New System.Drawing.Size(168, 21)
        Me.soStatus.TabIndex = 24
        Me.soStatus.Text = "soStatus"
        '
        'soCompleted
        '
        Me.soCompleted.Format = System.Windows.Forms.DateTimePickerFormat.[Short]
        Me.soCompleted.Location = New System.Drawing.Point(392, 45)
        Me.soCompleted.Name = "soCompleted"
        Me.soCompleted.Size = New System.Drawing.Size(96, 20)
        Me.soCompleted.TabIndex = 23
        '
        'soCoversThru
        '
        Me.soCoversThru.Format = System.Windows.Forms.DateTimePickerFormat.[Short]
        Me.soCoversThru.Location = New System.Drawing.Point(488, 72)
        Me.soCoversThru.Name = "soCoversThru"
        Me.soCoversThru.Size = New System.Drawing.Size(96, 20)
        Me.soCoversThru.TabIndex = 22
        '
        'soCoversFrom
        '
        Me.soCoversFrom.Format = System.Windows.Forms.DateTimePickerFormat.[Short]
        Me.soCoversFrom.Location = New System.Drawing.Point(360, 72)
        Me.soCoversFrom.Name = "soCoversFrom"
        Me.soCoversFrom.Size = New System.Drawing.Size(96, 20)
        Me.soCoversFrom.TabIndex = 21
        '
        'soTarget
        '
        Me.soTarget.Format = System.Windows.Forms.DateTimePickerFormat.[Short]
        Me.soTarget.Location = New System.Drawing.Point(218, 45)
        Me.soTarget.Name = "soTarget"
        Me.soTarget.Size = New System.Drawing.Size(96, 20)
        Me.soTarget.TabIndex = 20
        '
        'soStart
        '
        Me.soStart.Format = System.Windows.Forms.DateTimePickerFormat.[Short]
        Me.soStart.Location = New System.Drawing.Point(64, 45)
        Me.soStart.Name = "soStart"
        Me.soStart.Size = New System.Drawing.Size(96, 20)
        Me.soStart.TabIndex = 19
        '
        'soReviewCheck
        '
        Me.soReviewCheck.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.soReviewCheck.Location = New System.Drawing.Point(656, 16)
        Me.soReviewCheck.Name = "soReviewCheck"
        Me.soReviewCheck.Size = New System.Drawing.Size(96, 24)
        Me.soReviewCheck.TabIndex = 18
        Me.soReviewCheck.Text = "In Review?"
        '
        'soText2
        '
        Me.soText2.Location = New System.Drawing.Point(208, 18)
        Me.soText2.Name = "soText2"
        Me.soText2.Size = New System.Drawing.Size(432, 20)
        Me.soText2.TabIndex = 17
        Me.soText2.Text = "soText2"
        '
        'soText1
        '
        Me.soText1.Location = New System.Drawing.Point(64, 18)
        Me.soText1.Name = "soText1"
        Me.soText1.Size = New System.Drawing.Size(80, 20)
        Me.soText1.TabIndex = 16
        Me.soText1.Text = "soText1"
        '
        'soNotes
        '
        Me.soNotes.AcceptsReturn = True
        Me.soNotes.AcceptsTab = True
        Me.soNotes.Location = New System.Drawing.Point(388, 168)
        Me.soNotes.Multiline = True
        Me.soNotes.Name = "soNotes"
        Me.soNotes.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.soNotes.Size = New System.Drawing.Size(355, 144)
        Me.soNotes.TabIndex = 15
        Me.soNotes.Text = "soNotes"
        '
        'Label14
        '
        Me.Label14.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label14.Location = New System.Drawing.Point(388, 144)
        Me.Label14.Name = "Label14"
        Me.Label14.Size = New System.Drawing.Size(272, 24)
        Me.Label14.TabIndex = 13
        Me.Label14.Text = "Notes    (F7 to import last completed note)"
        Me.Label14.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label13
        '
        Me.Label13.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label13.Location = New System.Drawing.Point(496, 101)
        Me.Label13.Name = "Label13"
        Me.Label13.Size = New System.Drawing.Size(80, 24)
        Me.Label13.TabIndex = 12
        Me.Label13.Text = "Discipline"
        Me.Label13.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label12
        '
        Me.Label12.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label12.Location = New System.Drawing.Point(464, 70)
        Me.Label12.Name = "Label12"
        Me.Label12.Size = New System.Drawing.Size(16, 24)
        Me.Label12.TabIndex = 11
        Me.Label12.Text = "-"
        Me.Label12.TextAlign = System.Drawing.ContentAlignment.MiddleCenter
        '
        'Label11
        '
        Me.Label11.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label11.Location = New System.Drawing.Point(296, 70)
        Me.Label11.Name = "Label11"
        Me.Label11.Size = New System.Drawing.Size(56, 24)
        Me.Label11.TabIndex = 10
        Me.Label11.Text = "Covers"
        Me.Label11.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label10
        '
        Me.Label10.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label10.Location = New System.Drawing.Point(496, 43)
        Me.Label10.Name = "Label10"
        Me.Label10.Size = New System.Drawing.Size(56, 24)
        Me.Label10.TabIndex = 9
        Me.Label10.Text = "Status"
        Me.Label10.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label9
        '
        Me.Label9.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label9.Location = New System.Drawing.Point(323, 43)
        Me.Label9.Name = "Label9"
        Me.Label9.Size = New System.Drawing.Size(88, 24)
        Me.Label9.TabIndex = 8
        Me.Label9.Text = "Completed"
        Me.Label9.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label8
        '
        Me.Label8.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label8.Location = New System.Drawing.Point(168, 43)
        Me.Label8.Name = "Label8"
        Me.Label8.Size = New System.Drawing.Size(56, 24)
        Me.Label8.TabIndex = 7
        Me.Label8.Text = "Target"
        Me.Label8.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label7
        '
        Me.Label7.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label7.Location = New System.Drawing.Point(152, 16)
        Me.Label7.Name = "Label7"
        Me.Label7.Size = New System.Drawing.Size(56, 24)
        Me.Label7.TabIndex = 6
        Me.Label7.Text = "Title"
        Me.Label7.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label6
        '
        Me.Label6.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label6.Location = New System.Drawing.Point(6, 144)
        Me.Label6.Name = "Label6"
        Me.Label6.Size = New System.Drawing.Size(88, 24)
        Me.Label6.TabIndex = 5
        Me.Label6.Text = "Instructions"
        Me.Label6.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label5
        '
        Me.Label5.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label5.Location = New System.Drawing.Point(6, 101)
        Me.Label5.Name = "Label5"
        Me.Label5.Size = New System.Drawing.Size(144, 24)
        Me.Label5.TabIndex = 4
        Me.Label5.Text = "Should be done"
        Me.Label5.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label3
        '
        Me.Label3.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label3.Location = New System.Drawing.Point(6, 70)
        Me.Label3.Name = "Label3"
        Me.Label3.Size = New System.Drawing.Size(80, 24)
        Me.Label3.TabIndex = 2
        Me.Label3.Text = "Responsible"
        Me.Label3.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label2
        '
        Me.Label2.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label2.Location = New System.Drawing.Point(6, 43)
        Me.Label2.Name = "Label2"
        Me.Label2.Size = New System.Drawing.Size(56, 24)
        Me.Label2.TabIndex = 1
        Me.Label2.Text = "Start"
        Me.Label2.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label1
        '
        Me.Label1.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label1.Location = New System.Drawing.Point(6, 16)
        Me.Label1.Name = "Label1"
        Me.Label1.Size = New System.Drawing.Size(56, 24)
        Me.Label1.TabIndex = 0
        Me.Label1.Text = "Obj #"
        Me.Label1.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'DataGrid1
        '
        Me.DataGrid1.AllowSorting = False
        Me.DataGrid1.BackgroundColor = System.Drawing.SystemColors.Control
        Me.DataGrid1.CaptionBackColor = System.Drawing.SystemColors.Control
        Me.DataGrid1.DataMember = ""
        Me.DataGrid1.HeaderForeColor = System.Drawing.SystemColors.ControlText
        Me.DataGrid1.Location = New System.Drawing.Point(8, 16)
        Me.DataGrid1.Name = "DataGrid1"
        Me.DataGrid1.Size = New System.Drawing.Size(768, 144)
        Me.DataGrid1.TabIndex = 0
        '
        'TabPage2
        '
        Me.TabPage2.BackColor = System.Drawing.SystemColors.Control
        Me.TabPage2.Controls.Add(Me.DateTimePicker6)
        Me.TabPage2.Controls.Add(Me.p2Combo5)
        Me.TabPage2.Controls.Add(Me.p2Label11)
        Me.TabPage2.Controls.Add(Me.p2Modi2)
        Me.TabPage2.Controls.Add(Me.Modi_Label)
        Me.TabPage2.Controls.Add(Me.HTextBox6)
        Me.TabPage2.Controls.Add(Me.p2Label16)
        Me.TabPage2.Controls.Add(Me.p2Text7)
        Me.TabPage2.Controls.Add(Me.p2Label15)
        Me.TabPage2.Controls.Add(Me.p2Check3)
        Me.TabPage2.Controls.Add(Me.p2Label17)
        Me.TabPage2.Controls.Add(Me.p2Text6)
        Me.TabPage2.Controls.Add(Me.p2Label13)
        Me.TabPage2.Controls.Add(Me.p2Combo1)
        Me.TabPage2.Controls.Add(Me.p2Label10)
        Me.TabPage2.Controls.Add(Me.p2Combo4)
        Me.TabPage2.Controls.Add(Me.p2Label14)
        Me.TabPage2.Controls.Add(Me.p2Check2)
        Me.TabPage2.Controls.Add(Me.p2Check1)
        Me.TabPage2.Controls.Add(Me.DateTimePicker5)
        Me.TabPage2.Controls.Add(Me.p2Label9)
        Me.TabPage2.Controls.Add(Me.g2Cancel)
        Me.TabPage2.Controls.Add(Me.g2OK)
        Me.TabPage2.Controls.Add(Me.tsWrittenBy)
        Me.TabPage2.Controls.Add(Me.g2Delete)
        Me.TabPage2.Controls.Add(Me.g2Edit)
        Me.TabPage2.Controls.Add(Me.g2Insert)
        Me.TabPage2.Controls.Add(Me.tsNotes)
        Me.TabPage2.Controls.Add(Me.tsUnits)
        Me.TabPage2.Controls.Add(Me.tsTimeOut)
        Me.TabPage2.Controls.Add(Me.tsTimeIn)
        Me.TabPage2.Controls.Add(Me.tsCoversThrough)
        Me.TabPage2.Controls.Add(Me.tsNoteDate)
        Me.TabPage2.Controls.Add(Me.p2Label3)
        Me.TabPage2.Controls.Add(Me.p2Label2)
        Me.TabPage2.Controls.Add(Me.p2Label7)
        Me.TabPage2.Controls.Add(Me.Label17)
        Me.TabPage2.Controls.Add(Me.p2Label5)
        Me.TabPage2.Controls.Add(Me.p2Label1)
        Me.TabPage2.Controls.Add(Me.p2Label6)
        Me.TabPage2.Controls.Add(Me.DataGrid2)
        Me.TabPage2.Location = New System.Drawing.Point(4, 22)
        Me.TabPage2.Name = "TabPage2"
        Me.TabPage2.Size = New System.Drawing.Size(784, 510)
        Me.TabPage2.TabIndex = 1
        Me.TabPage2.Text = "Time Slips"
        '
        'DateTimePicker6
        '
        Me.DateTimePicker6.Enabled = False
        Me.DateTimePicker6.Format = System.Windows.Forms.DateTimePickerFormat.Time
        Me.DateTimePicker6.Location = New System.Drawing.Point(465, 251)
        Me.DateTimePicker6.MinDate = New Date(1900, 1, 1, 0, 0, 0, 0)
        Me.DateTimePicker6.Name = "DateTimePicker6"
        Me.DateTimePicker6.ShowUpDown = True
        Me.DateTimePicker6.Size = New System.Drawing.Size(96, 20)
        Me.DateTimePicker6.TabIndex = 52
        '
        'p2Combo5
        '
        Me.p2Combo5.FormattingEnabled = True
        Me.p2Combo5.Location = New System.Drawing.Point(429, 297)
        Me.p2Combo5.Name = "p2Combo5"
        Me.p2Combo5.Size = New System.Drawing.Size(208, 21)
        Me.p2Combo5.TabIndex = 51
        '
        'p2Label11
        '
        Me.p2Label11.AutoSize = True
        Me.p2Label11.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.p2Label11.Location = New System.Drawing.Point(320, 300)
        Me.p2Label11.Name = "p2Label11"
        Me.p2Label11.Size = New System.Drawing.Size(100, 15)
        Me.p2Label11.TabIndex = 50
        Me.p2Label11.Text = "Treating Provider"
        Me.p2Label11.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'p2Modi2
        '
        Me.p2Modi2.Enabled = False
        Me.p2Modi2.Location = New System.Drawing.Point(564, 274)
        Me.p2Modi2.Name = "p2Modi2"
        Me.p2Modi2.Size = New System.Drawing.Size(147, 20)
        Me.p2Modi2.TabIndex = 49
        '
        'Modi_Label
        '
        Me.Modi_Label.AutoSize = True
        Me.Modi_Label.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Modi_Label.Location = New System.Drawing.Point(489, 277)
        Me.Modi_Label.Name = "Modi_Label"
        Me.Modi_Label.Size = New System.Drawing.Size(58, 15)
        Me.Modi_Label.TabIndex = 48
        Me.Modi_Label.Text = "Modifiers"
        Me.Modi_Label.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'HTextBox6
        '
        Me.HTextBox6.Enabled = False
        Me.HTextBox6.Location = New System.Drawing.Point(330, 274)
        Me.HTextBox6.Name = "HTextBox6"
        Me.HTextBox6.Size = New System.Drawing.Size(147, 20)
        Me.HTextBox6.TabIndex = 47
        '
        'p2Label16
        '
        Me.p2Label16.AutoSize = True
        Me.p2Label16.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.p2Label16.Location = New System.Drawing.Point(264, 277)
        Me.p2Label16.Name = "p2Label16"
        Me.p2Label16.Size = New System.Drawing.Size(49, 15)
        Me.p2Label16.TabIndex = 46
        Me.p2Label16.Text = "Product"
        Me.p2Label16.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'p2Text7
        '
        Me.p2Text7.Enabled = False
        Me.p2Text7.Location = New System.Drawing.Point(96, 274)
        Me.p2Text7.Name = "p2Text7"
        Me.p2Text7.Size = New System.Drawing.Size(147, 20)
        Me.p2Text7.TabIndex = 45
        '
        'p2Label15
        '
        Me.p2Label15.AutoSize = True
        Me.p2Label15.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.p2Label15.Location = New System.Drawing.Point(18, 277)
        Me.p2Label15.Name = "p2Label15"
        Me.p2Label15.Size = New System.Drawing.Size(64, 15)
        Me.p2Label15.TabIndex = 44
        Me.p2Label15.Text = "Procedure"
        Me.p2Label15.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'p2Check3
        '
        Me.p2Check3.AutoSize = True
        Me.p2Check3.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.p2Check3.Location = New System.Drawing.Point(579, 253)
        Me.p2Check3.Name = "p2Check3"
        Me.p2Check3.Size = New System.Drawing.Size(100, 17)
        Me.p2Check3.TabIndex = 43
        Me.p2Check3.Text = "Clear and Rebill"
        Me.p2Check3.UseVisualStyleBackColor = True
        '
        'p2Label17
        '
        Me.p2Label17.AutoSize = True
        Me.p2Label17.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.p2Label17.Location = New System.Drawing.Point(355, 254)
        Me.p2Label17.Name = "p2Label17"
        Me.p2Label17.Size = New System.Drawing.Size(95, 15)
        Me.p2Label17.TabIndex = 41
        Me.p2Label17.Text = "Sent to EZClaim"
        Me.p2Label17.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'p2Text6
        '
        Me.p2Text6.Enabled = False
        Me.p2Text6.Location = New System.Drawing.Point(244, 251)
        Me.p2Text6.Name = "p2Text6"
        Me.p2Text6.Size = New System.Drawing.Size(100, 20)
        Me.p2Text6.TabIndex = 40
        '
        'p2Label13
        '
        Me.p2Label13.AutoSize = True
        Me.p2Label13.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.p2Label13.Location = New System.Drawing.Point(167, 254)
        Me.p2Label13.Name = "p2Label13"
        Me.p2Label13.Size = New System.Drawing.Size(56, 15)
        Me.p2Label13.TabIndex = 39
        Me.p2Label13.Text = "Unit Cost"
        Me.p2Label13.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'p2Combo1
        '
        Me.p2Combo1.FormattingEnabled = True
        Me.p2Combo1.Location = New System.Drawing.Point(96, 227)
        Me.p2Combo1.Name = "p2Combo1"
        Me.p2Combo1.Size = New System.Drawing.Size(149, 21)
        Me.p2Combo1.TabIndex = 38
        '
        'p2Label10
        '
        Me.p2Label10.AutoSize = True
        Me.p2Label10.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.p2Label10.Location = New System.Drawing.Point(5, 230)
        Me.p2Label10.Name = "p2Label10"
        Me.p2Label10.Size = New System.Drawing.Size(77, 15)
        Me.p2Label10.TabIndex = 37
        Me.p2Label10.Text = "Type of Units"
        Me.p2Label10.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'p2Combo4
        '
        Me.p2Combo4.Font = New System.Drawing.Font("Courier New", 8.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.p2Combo4.FormattingEnabled = True
        Me.p2Combo4.Location = New System.Drawing.Point(165, 202)
        Me.p2Combo4.Name = "p2Combo4"
        Me.p2Combo4.Size = New System.Drawing.Size(608, 22)
        Me.p2Combo4.TabIndex = 36
        '
        'p2Label14
        '
        Me.p2Label14.AutoSize = True
        Me.p2Label14.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.p2Label14.Location = New System.Drawing.Point(77, 205)
        Me.p2Label14.Name = "p2Label14"
        Me.p2Label14.Size = New System.Drawing.Size(54, 15)
        Me.p2Label14.TabIndex = 35
        Me.p2Label14.Text = "Pr. Code"
        Me.p2Label14.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'p2Check2
        '
        Me.p2Check2.AutoSize = True
        Me.p2Check2.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.p2Check2.Location = New System.Drawing.Point(8, 204)
        Me.p2Check2.Name = "p2Check2"
        Me.p2Check2.Size = New System.Drawing.Size(59, 17)
        Me.p2Check2.TabIndex = 34
        Me.p2Check2.Text = "Billable"
        Me.p2Check2.UseVisualStyleBackColor = True
        '
        'p2Check1
        '
        Me.p2Check1.AutoSize = True
        Me.p2Check1.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.p2Check1.Location = New System.Drawing.Point(8, 179)
        Me.p2Check1.Name = "p2Check1"
        Me.p2Check1.Size = New System.Drawing.Size(120, 17)
        Me.p2Check1.TabIndex = 33
        Me.p2Check1.Text = "Covers Date Range"
        Me.p2Check1.UseVisualStyleBackColor = True
        '
        'DateTimePicker5
        '
        Me.DateTimePicker5.Format = System.Windows.Forms.DateTimePickerFormat.[Short]
        Me.DateTimePicker5.Location = New System.Drawing.Point(679, 177)
        Me.DateTimePicker5.MinDate = New Date(1900, 1, 1, 0, 0, 0, 0)
        Me.DateTimePicker5.Name = "DateTimePicker5"
        Me.DateTimePicker5.Size = New System.Drawing.Size(96, 20)
        Me.DateTimePicker5.TabIndex = 32
        '
        'p2Label9
        '
        Me.p2Label9.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.p2Label9.Location = New System.Drawing.Point(567, 175)
        Me.p2Label9.Name = "p2Label9"
        Me.p2Label9.Size = New System.Drawing.Size(104, 24)
        Me.p2Label9.TabIndex = 31
        Me.p2Label9.Text = "Date Revised"
        Me.p2Label9.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'g2Cancel
        '
        Me.g2Cancel.Location = New System.Drawing.Point(400, 152)
        Me.g2Cancel.Name = "g2Cancel"
        Me.g2Cancel.Size = New System.Drawing.Size(88, 24)
        Me.g2Cancel.TabIndex = 30
        Me.g2Cancel.Text = "Cancel"
        '
        'g2OK
        '
        Me.g2OK.Location = New System.Drawing.Point(304, 152)
        Me.g2OK.Name = "g2OK"
        Me.g2OK.Size = New System.Drawing.Size(88, 24)
        Me.g2OK.TabIndex = 29
        Me.g2OK.Text = "OK"
        '
        'tsWrittenBy
        '
        Me.tsWrittenBy.FormattingEnabled = True
        Me.tsWrittenBy.Location = New System.Drawing.Point(96, 297)
        Me.tsWrittenBy.Name = "tsWrittenBy"
        Me.tsWrittenBy.Size = New System.Drawing.Size(208, 21)
        Me.tsWrittenBy.TabIndex = 28
        Me.tsWrittenBy.Text = "tsWrittenBy"
        '
        'g2Delete
        '
        Me.g2Delete.Location = New System.Drawing.Point(208, 152)
        Me.g2Delete.Name = "g2Delete"
        Me.g2Delete.Size = New System.Drawing.Size(88, 24)
        Me.g2Delete.TabIndex = 27
        Me.g2Delete.Text = "Delete"
        '
        'g2Edit
        '
        Me.g2Edit.Location = New System.Drawing.Point(104, 152)
        Me.g2Edit.Name = "g2Edit"
        Me.g2Edit.Size = New System.Drawing.Size(88, 24)
        Me.g2Edit.TabIndex = 26
        Me.g2Edit.Text = "Edit"
        '
        'g2Insert
        '
        Me.g2Insert.Location = New System.Drawing.Point(8, 152)
        Me.g2Insert.Name = "g2Insert"
        Me.g2Insert.Size = New System.Drawing.Size(88, 24)
        Me.g2Insert.TabIndex = 25
        Me.g2Insert.Text = "Insert"
        '
        'tsNotes
        '
        Me.tsNotes.AcceptsReturn = True
        Me.tsNotes.AcceptsTab = True
        Me.tsNotes.Location = New System.Drawing.Point(64, 321)
        Me.tsNotes.Multiline = True
        Me.tsNotes.Name = "tsNotes"
        Me.tsNotes.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.tsNotes.Size = New System.Drawing.Size(704, 173)
        Me.tsNotes.TabIndex = 15
        Me.tsNotes.Text = "tsNotes"
        '
        'tsUnits
        '
        Me.tsUnits.Location = New System.Drawing.Point(96, 251)
        Me.tsUnits.Name = "tsUnits"
        Me.tsUnits.Size = New System.Drawing.Size(56, 20)
        Me.tsUnits.TabIndex = 13
        '
        'tsTimeOut
        '
        Me.tsTimeOut.Format = System.Windows.Forms.DateTimePickerFormat.Time
        Me.tsTimeOut.Location = New System.Drawing.Point(497, 227)
        Me.tsTimeOut.MinDate = New Date(1900, 1, 1, 0, 0, 0, 0)
        Me.tsTimeOut.Name = "tsTimeOut"
        Me.tsTimeOut.ShowUpDown = True
        Me.tsTimeOut.Size = New System.Drawing.Size(96, 20)
        Me.tsTimeOut.TabIndex = 12
        '
        'tsTimeIn
        '
        Me.tsTimeIn.Format = System.Windows.Forms.DateTimePickerFormat.Time
        Me.tsTimeIn.Location = New System.Drawing.Point(323, 227)
        Me.tsTimeIn.MinDate = New Date(1900, 1, 1, 0, 0, 0, 0)
        Me.tsTimeIn.Name = "tsTimeIn"
        Me.tsTimeIn.ShowUpDown = True
        Me.tsTimeIn.Size = New System.Drawing.Size(96, 20)
        Me.tsTimeIn.TabIndex = 11
        '
        'tsCoversThrough
        '
        Me.tsCoversThrough.Format = System.Windows.Forms.DateTimePickerFormat.[Short]
        Me.tsCoversThrough.Location = New System.Drawing.Point(450, 179)
        Me.tsCoversThrough.MinDate = New Date(1900, 1, 1, 0, 0, 0, 0)
        Me.tsCoversThrough.Name = "tsCoversThrough"
        Me.tsCoversThrough.Size = New System.Drawing.Size(96, 20)
        Me.tsCoversThrough.TabIndex = 10
        '
        'tsNoteDate
        '
        Me.tsNoteDate.Format = System.Windows.Forms.DateTimePickerFormat.[Short]
        Me.tsNoteDate.Location = New System.Drawing.Point(234, 179)
        Me.tsNoteDate.MinDate = New Date(1900, 1, 1, 0, 0, 0, 0)
        Me.tsNoteDate.Name = "tsNoteDate"
        Me.tsNoteDate.Size = New System.Drawing.Size(96, 20)
        Me.tsNoteDate.TabIndex = 9
        '
        'p2Label3
        '
        Me.p2Label3.AutoSize = True
        Me.p2Label3.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.p2Label3.Location = New System.Drawing.Point(47, 254)
        Me.p2Label3.Name = "p2Label3"
        Me.p2Label3.Size = New System.Drawing.Size(35, 15)
        Me.p2Label3.TabIndex = 8
        Me.p2Label3.Text = "Units"
        Me.p2Label3.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'p2Label2
        '
        Me.p2Label2.AutoSize = True
        Me.p2Label2.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.p2Label2.Location = New System.Drawing.Point(427, 230)
        Me.p2Label2.Name = "p2Label2"
        Me.p2Label2.Size = New System.Drawing.Size(57, 15)
        Me.p2Label2.TabIndex = 7
        Me.p2Label2.Text = "Time Out"
        Me.p2Label2.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'p2Label7
        '
        Me.p2Label7.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.p2Label7.Location = New System.Drawing.Point(338, 177)
        Me.p2Label7.Name = "p2Label7"
        Me.p2Label7.Size = New System.Drawing.Size(104, 24)
        Me.p2Label7.TabIndex = 6
        Me.p2Label7.Text = "Covers Through"
        Me.p2Label7.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label17
        '
        Me.Label17.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label17.Location = New System.Drawing.Point(8, 325)
        Me.Label17.Name = "Label17"
        Me.Label17.Size = New System.Drawing.Size(56, 24)
        Me.Label17.TabIndex = 5
        Me.Label17.Text = "Notes"
        Me.Label17.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'p2Label5
        '
        Me.p2Label5.AutoSize = True
        Me.p2Label5.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.p2Label5.Location = New System.Drawing.Point(21, 300)
        Me.p2Label5.Name = "p2Label5"
        Me.p2Label5.Size = New System.Drawing.Size(61, 15)
        Me.p2Label5.TabIndex = 4
        Me.p2Label5.Text = "Written By"
        Me.p2Label5.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'p2Label1
        '
        Me.p2Label1.AutoSize = True
        Me.p2Label1.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.p2Label1.Location = New System.Drawing.Point(251, 230)
        Me.p2Label1.Name = "p2Label1"
        Me.p2Label1.Size = New System.Drawing.Size(48, 15)
        Me.p2Label1.TabIndex = 3
        Me.p2Label1.Text = "Time In"
        Me.p2Label1.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'p2Label6
        '
        Me.p2Label6.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.p2Label6.Location = New System.Drawing.Point(162, 177)
        Me.p2Label6.Name = "p2Label6"
        Me.p2Label6.Size = New System.Drawing.Size(72, 24)
        Me.p2Label6.TabIndex = 2
        Me.p2Label6.Text = "Note Date"
        Me.p2Label6.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'DataGrid2
        '
        Me.DataGrid2.AllowSorting = False
        Me.DataGrid2.BackgroundColor = System.Drawing.SystemColors.Control
        Me.DataGrid2.DataMember = ""
        Me.DataGrid2.HeaderForeColor = System.Drawing.SystemColors.ControlText
        Me.DataGrid2.Location = New System.Drawing.Point(8, 8)
        Me.DataGrid2.Name = "DataGrid2"
        Me.DataGrid2.Size = New System.Drawing.Size(768, 144)
        Me.DataGrid2.TabIndex = 1
        '
        'TabPage3
        '
        Me.TabPage3.BackColor = System.Drawing.SystemColors.Control
        Me.TabPage3.Controls.Add(Me.p3Check1)
        Me.TabPage3.Controls.Add(Me.Button2)
        Me.TabPage3.Controls.Add(Me.Button1)
        Me.TabPage3.Controls.Add(Me.HTextBox1)
        Me.TabPage3.Controls.Add(Me.p3Combo3)
        Me.TabPage3.Controls.Add(Me.p3Combo2)
        Me.TabPage3.Controls.Add(Me.Text8)
        Me.TabPage3.Controls.Add(Me.Text7)
        Me.TabPage3.Controls.Add(Me.Text5)
        Me.TabPage3.Controls.Add(Me.p3Combo1)
        Me.TabPage3.Controls.Add(Me.Text3)
        Me.TabPage3.Controls.Add(Me.Text12)
        Me.TabPage3.Controls.Add(Me.Text4)
        Me.TabPage3.Controls.Add(Me.Modi1)
        Me.TabPage3.Controls.Add(Me.Text2)
        Me.TabPage3.Controls.Add(Me.Text1)
        Me.TabPage3.Controls.Add(Me.combo4)
        Me.TabPage3.Controls.Add(Me.provider_combo)
        Me.TabPage3.Controls.Add(Me.progloc_combo)
        Me.TabPage3.Controls.Add(Me.ru_combo)
        Me.TabPage3.Controls.Add(Me.progtype_Combo)
        Me.TabPage3.Controls.Add(Me.status_Combo)
        Me.TabPage3.Controls.Add(Me.DateTimePicker2)
        Me.TabPage3.Controls.Add(Me.DateTimePicker1)
        Me.TabPage3.Controls.Add(Me.subtitle_Text)
        Me.TabPage3.Controls.Add(Me.title_Text)
        Me.TabPage3.Controls.Add(Me.Label43)
        Me.TabPage3.Controls.Add(Me.Label42)
        Me.TabPage3.Controls.Add(Me.Label41)
        Me.TabPage3.Controls.Add(Me.Label40)
        Me.TabPage3.Controls.Add(Me.Label39)
        Me.TabPage3.Controls.Add(Me.Label38)
        Me.TabPage3.Controls.Add(Me.Label37)
        Me.TabPage3.Controls.Add(Me.Label36)
        Me.TabPage3.Controls.Add(Me.Label35)
        Me.TabPage3.Controls.Add(Me.Label34)
        Me.TabPage3.Controls.Add(Me.p3Check2)
        Me.TabPage3.Controls.Add(Me.Label33)
        Me.TabPage3.Controls.Add(Me.Label32)
        Me.TabPage3.Controls.Add(Me.Label31)
        Me.TabPage3.Controls.Add(Me.Label30)
        Me.TabPage3.Controls.Add(Me.Label29)
        Me.TabPage3.Controls.Add(Me.Label28)
        Me.TabPage3.Controls.Add(Me.Label27)
        Me.TabPage3.Controls.Add(Me.Label26)
        Me.TabPage3.Controls.Add(Me.Label25)
        Me.TabPage3.Controls.Add(Me.Label24)
        Me.TabPage3.Controls.Add(Me.Label23)
        Me.TabPage3.Controls.Add(Me.Label22)
        Me.TabPage3.Controls.Add(Me.Label21)
        Me.TabPage3.Controls.Add(Me.p3_Label10)
        Me.TabPage3.Location = New System.Drawing.Point(4, 22)
        Me.TabPage3.Name = "TabPage3"
        Me.TabPage3.Size = New System.Drawing.Size(784, 510)
        Me.TabPage3.TabIndex = 2
        Me.TabPage3.Text = "Billing Info"
        '
        'p3Check1
        '
        Me.p3Check1.AutoSize = True
        Me.p3Check1.Location = New System.Drawing.Point(8, 7)
        Me.p3Check1.Name = "p3Check1"
        Me.p3Check1.Size = New System.Drawing.Size(418, 17)
        Me.p3Check1.TabIndex = 1
        Me.p3Check1.Text = "Create Enrollment/Ongoing Support for this Service Objective (Required for Billin" & _
            "g)?"
        Me.p3Check1.UseVisualStyleBackColor = True
        '
        'Button2
        '
        Me.Button2.Location = New System.Drawing.Point(360, 482)
        Me.Button2.Name = "Button2"
        Me.Button2.Size = New System.Drawing.Size(75, 23)
        Me.Button2.TabIndex = 50
        Me.Button2.Text = "Cancel"
        Me.Button2.UseVisualStyleBackColor = True
        '
        'Button1
        '
        Me.Button1.Location = New System.Drawing.Point(282, 482)
        Me.Button1.Name = "Button1"
        Me.Button1.Size = New System.Drawing.Size(75, 23)
        Me.Button1.TabIndex = 49
        Me.Button1.Text = "Create"
        Me.Button1.UseVisualStyleBackColor = True
        '
        'HTextBox1
        '
        Me.HTextBox1.Location = New System.Drawing.Point(69, 271)
        Me.HTextBox1.Multiline = True
        Me.HTextBox1.Name = "HTextBox1"
        Me.HTextBox1.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.HTextBox1.Size = New System.Drawing.Size(685, 207)
        Me.HTextBox1.TabIndex = 48
        '
        'p3Combo3
        '
        Me.p3Combo3.FormattingEnabled = True
        Me.p3Combo3.Location = New System.Drawing.Point(367, 235)
        Me.p3Combo3.Name = "p3Combo3"
        Me.p3Combo3.Size = New System.Drawing.Size(172, 21)
        Me.p3Combo3.TabIndex = 47
        '
        'p3Combo2
        '
        Me.p3Combo2.FormattingEnabled = True
        Me.p3Combo2.Location = New System.Drawing.Point(93, 235)
        Me.p3Combo2.Name = "p3Combo2"
        Me.p3Combo2.Size = New System.Drawing.Size(165, 21)
        Me.p3Combo2.TabIndex = 46
        '
        'Text8
        '
        Me.Text8.Enabled = False
        Me.Text8.Location = New System.Drawing.Point(537, 209)
        Me.Text8.Name = "Text8"
        Me.Text8.Size = New System.Drawing.Size(82, 20)
        Me.Text8.TabIndex = 45
        '
        'Text7
        '
        Me.Text7.Enabled = False
        Me.Text7.Location = New System.Drawing.Point(405, 209)
        Me.Text7.Name = "Text7"
        Me.Text7.Size = New System.Drawing.Size(82, 20)
        Me.Text7.TabIndex = 44
        '
        'Text5
        '
        Me.Text5.Enabled = False
        Me.Text5.Location = New System.Drawing.Point(250, 209)
        Me.Text5.Name = "Text5"
        Me.Text5.Size = New System.Drawing.Size(82, 20)
        Me.Text5.TabIndex = 43
        '
        'p3Combo1
        '
        Me.p3Combo1.FormattingEnabled = True
        Me.p3Combo1.Location = New System.Drawing.Point(81, 209)
        Me.p3Combo1.Name = "p3Combo1"
        Me.p3Combo1.Size = New System.Drawing.Size(104, 21)
        Me.p3Combo1.TabIndex = 42
        '
        'Text3
        '
        Me.Text3.Enabled = False
        Me.Text3.Location = New System.Drawing.Point(631, 181)
        Me.Text3.Name = "Text3"
        Me.Text3.Size = New System.Drawing.Size(100, 20)
        Me.Text3.TabIndex = 41
        '
        'Text12
        '
        Me.Text12.Location = New System.Drawing.Point(459, 181)
        Me.Text12.Name = "Text12"
        Me.Text12.Size = New System.Drawing.Size(100, 20)
        Me.Text12.TabIndex = 40
        '
        'Text4
        '
        Me.Text4.Location = New System.Drawing.Point(293, 181)
        Me.Text4.Name = "Text4"
        Me.Text4.Size = New System.Drawing.Size(100, 20)
        Me.Text4.TabIndex = 39
        '
        'Modi1
        '
        Me.Modi1.Enabled = False
        Me.Modi1.Location = New System.Drawing.Point(445, 151)
        Me.Modi1.Name = "Modi1"
        Me.Modi1.Size = New System.Drawing.Size(100, 20)
        Me.Modi1.TabIndex = 38
        '
        'Text2
        '
        Me.Text2.Enabled = False
        Me.Text2.Location = New System.Drawing.Point(273, 151)
        Me.Text2.Name = "Text2"
        Me.Text2.Size = New System.Drawing.Size(100, 20)
        Me.Text2.TabIndex = 37
        '
        'Text1
        '
        Me.Text1.Enabled = False
        Me.Text1.Location = New System.Drawing.Point(117, 151)
        Me.Text1.Name = "Text1"
        Me.Text1.Size = New System.Drawing.Size(100, 20)
        Me.Text1.TabIndex = 36
        '
        'combo4
        '
        Me.combo4.Font = New System.Drawing.Font("Courier New", 9.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.combo4.FormattingEnabled = True
        Me.combo4.Location = New System.Drawing.Point(59, 120)
        Me.combo4.Name = "combo4"
        Me.combo4.Size = New System.Drawing.Size(709, 23)
        Me.combo4.TabIndex = 35
        '
        'provider_combo
        '
        Me.provider_combo.FormattingEnabled = True
        Me.provider_combo.Location = New System.Drawing.Point(599, 89)
        Me.provider_combo.Name = "provider_combo"
        Me.provider_combo.Size = New System.Drawing.Size(169, 21)
        Me.provider_combo.TabIndex = 34
        '
        'progloc_combo
        '
        Me.progloc_combo.FormattingEnabled = True
        Me.progloc_combo.Location = New System.Drawing.Point(323, 89)
        Me.progloc_combo.Name = "progloc_combo"
        Me.progloc_combo.Size = New System.Drawing.Size(205, 21)
        Me.progloc_combo.TabIndex = 33
        '
        'ru_combo
        '
        Me.ru_combo.FormattingEnabled = True
        Me.ru_combo.Location = New System.Drawing.Point(53, 89)
        Me.ru_combo.Name = "ru_combo"
        Me.ru_combo.Size = New System.Drawing.Size(205, 21)
        Me.ru_combo.TabIndex = 32
        '
        'progtype_Combo
        '
        Me.progtype_Combo.FormattingEnabled = True
        Me.progtype_Combo.Location = New System.Drawing.Point(550, 59)
        Me.progtype_Combo.Name = "progtype_Combo"
        Me.progtype_Combo.Size = New System.Drawing.Size(121, 21)
        Me.progtype_Combo.TabIndex = 31
        '
        'status_Combo
        '
        Me.status_Combo.FormattingEnabled = True
        Me.status_Combo.Location = New System.Drawing.Point(367, 59)
        Me.status_Combo.Name = "status_Combo"
        Me.status_Combo.Size = New System.Drawing.Size(121, 21)
        Me.status_Combo.TabIndex = 30
        '
        'DateTimePicker2
        '
        Me.DateTimePicker2.Format = System.Windows.Forms.DateTimePickerFormat.[Short]
        Me.DateTimePicker2.Location = New System.Drawing.Point(198, 58)
        Me.DateTimePicker2.Name = "DateTimePicker2"
        Me.DateTimePicker2.Size = New System.Drawing.Size(98, 20)
        Me.DateTimePicker2.TabIndex = 29
        '
        'DateTimePicker1
        '
        Me.DateTimePicker1.Format = System.Windows.Forms.DateTimePickerFormat.[Short]
        Me.DateTimePicker1.Location = New System.Drawing.Point(39, 58)
        Me.DateTimePicker1.Name = "DateTimePicker1"
        Me.DateTimePicker1.Size = New System.Drawing.Size(98, 20)
        Me.DateTimePicker1.TabIndex = 28
        '
        'subtitle_Text
        '
        Me.subtitle_Text.Location = New System.Drawing.Point(471, 31)
        Me.subtitle_Text.Name = "subtitle_Text"
        Me.subtitle_Text.Size = New System.Drawing.Size(305, 20)
        Me.subtitle_Text.TabIndex = 27
        '
        'title_Text
        '
        Me.title_Text.Location = New System.Drawing.Point(39, 31)
        Me.title_Text.Name = "title_Text"
        Me.title_Text.Size = New System.Drawing.Size(329, 20)
        Me.title_Text.TabIndex = 26
        '
        'Label43
        '
        Me.Label43.AutoSize = True
        Me.Label43.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label43.Location = New System.Drawing.Point(5, 266)
        Me.Label43.Name = "Label43"
        Me.Label43.Size = New System.Drawing.Size(56, 13)
        Me.Label43.TabIndex = 25
        Me.Label43.Text = "Comments"
        '
        'Label42
        '
        Me.Label42.AutoSize = True
        Me.Label42.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label42.Location = New System.Drawing.Point(268, 238)
        Me.Label42.Name = "Label42"
        Me.Label42.Size = New System.Drawing.Size(87, 13)
        Me.Label42.TabIndex = 24
        Me.Label42.Text = "Billing Frequency"
        '
        'Label41
        '
        Me.Label41.AutoSize = True
        Me.Label41.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label41.Location = New System.Drawing.Point(5, 238)
        Me.Label41.Name = "Label41"
        Me.Label41.Size = New System.Drawing.Size(82, 13)
        Me.Label41.TabIndex = 23
        Me.Label41.Text = "Funding Source"
        '
        'Label40
        '
        Me.Label40.AutoSize = True
        Me.Label40.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label40.Location = New System.Drawing.Point(491, 212)
        Me.Label40.Name = "Label40"
        Me.Label40.Size = New System.Drawing.Size(41, 13)
        Me.Label40.TabIndex = 22
        Me.Label40.Text = "$ Used"
        '
        'Label39
        '
        Me.Label39.AutoSize = True
        Me.Label39.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label39.Location = New System.Drawing.Point(338, 212)
        Me.Label39.Name = "Label39"
        Me.Label39.Size = New System.Drawing.Size(59, 13)
        Me.Label39.TabIndex = 21
        Me.Label39.Text = "Units Used"
        '
        'Label38
        '
        Me.Label38.AutoSize = True
        Me.Label38.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label38.Location = New System.Drawing.Point(195, 212)
        Me.Label38.Name = "Label38"
        Me.Label38.Size = New System.Drawing.Size(50, 13)
        Me.Label38.TabIndex = 20
        Me.Label38.Text = "Unit Cost"
        '
        'Label37
        '
        Me.Label37.AutoSize = True
        Me.Label37.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label37.Location = New System.Drawing.Point(5, 212)
        Me.Label37.Name = "Label37"
        Me.Label37.Size = New System.Drawing.Size(70, 13)
        Me.Label37.TabIndex = 19
        Me.Label37.Text = "Type of Units"
        '
        'Label36
        '
        Me.Label36.AutoSize = True
        Me.Label36.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label36.Location = New System.Drawing.Point(579, 184)
        Me.Label36.Name = "Label36"
        Me.Label36.Size = New System.Drawing.Size(46, 13)
        Me.Label36.TabIndex = 18
        Me.Label36.Text = "Balance"
        '
        'Label35
        '
        Me.Label35.AutoSize = True
        Me.Label35.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label35.Location = New System.Drawing.Point(402, 184)
        Me.Label35.Name = "Label35"
        Me.Label35.Size = New System.Drawing.Size(51, 13)
        Me.Label35.TabIndex = 17
        Me.Label35.Text = "Allocated"
        '
        'Label34
        '
        Me.Label34.AutoSize = True
        Me.Label34.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label34.Location = New System.Drawing.Point(195, 184)
        Me.Label34.Name = "Label34"
        Me.Label34.Size = New System.Drawing.Size(92, 13)
        Me.Label34.TabIndex = 16
        Me.Label34.Text = "Approved Amount"
        '
        'p3Check2
        '
        Me.p3Check2.AutoSize = True
        Me.p3Check2.Location = New System.Drawing.Point(18, 183)
        Me.p3Check2.Name = "p3Check2"
        Me.p3Check2.Size = New System.Drawing.Size(156, 17)
        Me.p3Check2.TabIndex = 15
        Me.p3Check2.Text = "Service Approved for Billing"
        Me.p3Check2.UseVisualStyleBackColor = True
        '
        'Label33
        '
        Me.Label33.AutoSize = True
        Me.Label33.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label33.Location = New System.Drawing.Point(390, 154)
        Me.Label33.Name = "Label33"
        Me.Label33.Size = New System.Drawing.Size(49, 13)
        Me.Label33.TabIndex = 14
        Me.Label33.Text = "Modifiers"
        '
        'Label32
        '
        Me.Label32.AutoSize = True
        Me.Label32.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label32.Location = New System.Drawing.Point(223, 154)
        Me.Label32.Name = "Label32"
        Me.Label32.Size = New System.Drawing.Size(44, 13)
        Me.Label32.TabIndex = 13
        Me.Label32.Text = "Product"
        '
        'Label31
        '
        Me.Label31.AutoSize = True
        Me.Label31.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label31.Location = New System.Drawing.Point(59, 154)
        Me.Label31.Name = "Label31"
        Me.Label31.Size = New System.Drawing.Size(56, 13)
        Me.Label31.TabIndex = 12
        Me.Label31.Text = "Procedure"
        '
        'Label30
        '
        Me.Label30.AutoSize = True
        Me.Label30.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label30.Location = New System.Drawing.Point(5, 123)
        Me.Label30.Name = "Label30"
        Me.Label30.Size = New System.Drawing.Size(48, 13)
        Me.Label30.TabIndex = 11
        Me.Label30.Text = "Pr. Code"
        '
        'Label29
        '
        Me.Label29.AutoSize = True
        Me.Label29.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label29.Location = New System.Drawing.Point(534, 92)
        Me.Label29.Name = "Label29"
        Me.Label29.Size = New System.Drawing.Size(46, 13)
        Me.Label29.TabIndex = 10
        Me.Label29.Text = "Provider"
        '
        'Label28
        '
        Me.Label28.AutoSize = True
        Me.Label28.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label28.Location = New System.Drawing.Point(268, 92)
        Me.Label28.Name = "Label28"
        Me.Label28.Size = New System.Drawing.Size(48, 13)
        Me.Label28.TabIndex = 9
        Me.Label28.Text = "Location"
        '
        'Label27
        '
        Me.Label27.AutoSize = True
        Me.Label27.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label27.Location = New System.Drawing.Point(5, 92)
        Me.Label27.Name = "Label27"
        Me.Label27.Size = New System.Drawing.Size(40, 13)
        Me.Label27.TabIndex = 8
        Me.Label27.Text = "County"
        '
        'Label26
        '
        Me.Label26.AutoSize = True
        Me.Label26.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label26.Location = New System.Drawing.Point(508, 62)
        Me.Label26.Name = "Label26"
        Me.Label26.Size = New System.Drawing.Size(31, 13)
        Me.Label26.TabIndex = 7
        Me.Label26.Text = "Type"
        '
        'Label25
        '
        Me.Label25.AutoSize = True
        Me.Label25.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label25.Location = New System.Drawing.Point(324, 62)
        Me.Label25.Name = "Label25"
        Me.Label25.Size = New System.Drawing.Size(37, 13)
        Me.Label25.TabIndex = 6
        Me.Label25.Text = "Status"
        '
        'Label24
        '
        Me.Label24.AutoSize = True
        Me.Label24.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label24.Location = New System.Drawing.Point(164, 62)
        Me.Label24.Name = "Label24"
        Me.Label24.Size = New System.Drawing.Size(26, 13)
        Me.Label24.TabIndex = 5
        Me.Label24.Text = "End"
        '
        'Label23
        '
        Me.Label23.AutoSize = True
        Me.Label23.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label23.Location = New System.Drawing.Point(5, 62)
        Me.Label23.Name = "Label23"
        Me.Label23.Size = New System.Drawing.Size(29, 13)
        Me.Label23.TabIndex = 4
        Me.Label23.Text = "Start"
        '
        'Label22
        '
        Me.Label22.AutoSize = True
        Me.Label22.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label22.Location = New System.Drawing.Point(374, 34)
        Me.Label22.Name = "Label22"
        Me.Label22.Size = New System.Drawing.Size(91, 13)
        Me.Label22.TabIndex = 3
        Me.Label22.Text = "Optional Sub-Title"
        '
        'Label21
        '
        Me.Label21.AutoSize = True
        Me.Label21.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label21.Location = New System.Drawing.Point(5, 34)
        Me.Label21.Name = "Label21"
        Me.Label21.Size = New System.Drawing.Size(27, 13)
        Me.Label21.TabIndex = 2
        Me.Label21.Text = "Title"
        '
        'p3_Label10
        '
        Me.p3_Label10.AutoSize = True
        Me.p3_Label10.Location = New System.Drawing.Point(5, 9)
        Me.p3_Label10.Name = "p3_Label10"
        Me.p3_Label10.Size = New System.Drawing.Size(355, 13)
        Me.p3_Label10.TabIndex = 0
        Me.p3_Label10.Text = "This Service Objective is tied to the following Enrollment/Ongoing Support"
        '
        'ServObj
        '
        Me.AutoScaleBaseSize = New System.Drawing.Size(5, 13)
        Me.ClientSize = New System.Drawing.Size(794, 568)
        Me.Controls.Add(Me.TabControl1)
        Me.Icon = CType(resources.GetObject("$this.Icon"), System.Drawing.Icon)
        Me.MinimumSize = New System.Drawing.Size(800, 600)
        Me.Name = "ServObj"
        Me.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent
        Me.Text = "Service Objectives"
        Me.Controls.SetChildIndex(Me.TabControl1, 0)
        Me.Controls.SetChildIndex(Me.btnOK, 0)
        Me.Controls.SetChildIndex(Me.btnCancel, 0)
        Me.Controls.SetChildIndex(Me.btnApply, 0)
        Me.Controls.SetChildIndex(Me.btnSpellChkr, 0)
        Me.TabControl1.ResumeLayout(False)
        Me.TabPage1.ResumeLayout(False)
        Me.GroupBox1.ResumeLayout(False)
        Me.GroupBox1.PerformLayout()
        CType(Me.Spinner1, System.ComponentModel.ISupportInitialize).EndInit()
        CType(Me.DataGrid1, System.ComponentModel.ISupportInitialize).EndInit()
        Me.TabPage2.ResumeLayout(False)
        Me.TabPage2.PerformLayout()
        CType(Me.tsUnits, System.ComponentModel.ISupportInitialize).EndInit()
        CType(Me.DataGrid2, System.ComponentModel.ISupportInitialize).EndInit()
        Me.TabPage3.ResumeLayout(False)
        Me.TabPage3.PerformLayout()
        Me.ResumeLayout(False)

    End Sub
    Friend WithEvents DateTimePicker5 As System.Windows.Forms.DateTimePicker
    Friend WithEvents p2Label9 As System.Windows.Forms.Label
    Friend WithEvents p2Check1 As System.Windows.Forms.CheckBox
    Friend WithEvents p2Check2 As System.Windows.Forms.CheckBox
    Friend WithEvents p2Combo4 As System.Windows.Forms.ComboBox
    Friend WithEvents p2Label14 As System.Windows.Forms.Label
    Friend WithEvents p2Combo1 As System.Windows.Forms.ComboBox
    Friend WithEvents p2Label10 As System.Windows.Forms.Label
    Friend WithEvents p2Label17 As System.Windows.Forms.Label
    Friend WithEvents p2Text6 As PPSmain.HTextBox
    Friend WithEvents p2Label13 As System.Windows.Forms.Label
    Friend WithEvents p2Check3 As System.Windows.Forms.CheckBox
    Friend WithEvents p2Modi2 As PPSmain.HTextBox
    Friend WithEvents Modi_Label As System.Windows.Forms.Label
    Friend WithEvents HTextBox6 As PPSmain.HTextBox
    Friend WithEvents p2Label16 As System.Windows.Forms.Label
    Friend WithEvents p2Text7 As PPSmain.HTextBox
    Friend WithEvents p2Label15 As System.Windows.Forms.Label
    Friend WithEvents p2Combo5 As System.Windows.Forms.ComboBox
    Friend WithEvents p2Label11 As System.Windows.Forms.Label
    Friend WithEvents DateTimePicker6 As System.Windows.Forms.DateTimePicker

End Class