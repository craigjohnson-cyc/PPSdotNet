<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class ReportScreen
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
        Me.ReportName = New System.Windows.Forms.Label
        Me.Label15 = New System.Windows.Forms.Label
        Me.Label17 = New System.Windows.Forms.Label
        Me.addCondition = New PPSmain.HTextBox
        Me.Command1 = New System.Windows.Forms.Button
        Me.Label1 = New System.Windows.Forms.Label
        Me.OptionGroup1 = New System.Windows.Forms.GroupBox
        Me.RadioButton3 = New System.Windows.Forms.RadioButton
        Me.RadioButton2 = New System.Windows.Forms.RadioButton
        Me.RadioButton1 = New System.Windows.Forms.RadioButton
        Me.Label19 = New System.Windows.Forms.Label
        Me.PrinterSelector = New System.Windows.Forms.ComboBox
        Me.PrintSetup = New System.Windows.Forms.Button
        Me.CliText = New System.Windows.Forms.Label
        Me.CliBox = New System.Windows.Forms.ComboBox
        Me.Label4 = New System.Windows.Forms.Label
        Me.SelCli = New System.Windows.Forms.ComboBox
        Me.SelStaff = New System.Windows.Forms.ComboBox
        Me.Label6 = New System.Windows.Forms.Label
        Me.StaffBox = New System.Windows.Forms.ComboBox
        Me.StaffTxt = New System.Windows.Forms.Label
        Me.SelDom = New System.Windows.Forms.ComboBox
        Me.Label13 = New System.Windows.Forms.Label
        Me.DomBox = New System.Windows.Forms.ComboBox
        Me.Label9 = New System.Windows.Forms.Label
        Me.Label7 = New System.Windows.Forms.Label
        Me.Label21 = New System.Windows.Forms.Label
        Me.Label5 = New System.Windows.Forms.Label
        Me.Label10 = New System.Windows.Forms.Label
        Me.LoCombo = New System.Windows.Forms.ComboBox
        Me.KeyBox = New System.Windows.Forms.ComboBox
        Me.ObjBox = New System.Windows.Forms.ComboBox
        Me.PlanBox = New System.Windows.Forms.ComboBox
        Me.Label8 = New System.Windows.Forms.Label
        Me.Label20 = New System.Windows.Forms.Label
        Me.Label11 = New System.Windows.Forms.Label
        Me.PlanCombo = New System.Windows.Forms.ListBox
        Me.RevisionCombo = New System.Windows.Forms.ListBox
        Me.SelObj = New System.Windows.Forms.ComboBox
        Me.SelPlan = New System.Windows.Forms.ComboBox
        Me.KeyText = New PPSmain.HTextBox
        Me.Label12 = New System.Windows.Forms.Label
        Me.Label2 = New System.Windows.Forms.Label
        Me.ProgBox = New System.Windows.Forms.ComboBox
        Me.Label16 = New System.Windows.Forms.Label
        Me.SelProg = New System.Windows.Forms.ComboBox
        Me.Label23 = New System.Windows.Forms.Label
        Me.DateTo = New System.Windows.Forms.DateTimePicker
        Me.Label22 = New System.Windows.Forms.Label
        Me.DateFrom = New System.Windows.Forms.DateTimePicker
        Me.Label3 = New System.Windows.Forms.Label
        Me.ReviewCombo = New System.Windows.Forms.ListBox
        Me.LuCombo = New System.Windows.Forms.ComboBox
        Me.Check7 = New System.Windows.Forms.CheckBox
        Me.Check8 = New System.Windows.Forms.CheckBox
        Me.Label14 = New System.Windows.Forms.Label
        Me.Unselected_Obj = New System.Windows.Forms.ListBox
        Me.Selected_Obj = New System.Windows.Forms.ListBox
        Me.Select_This_Obj = New System.Windows.Forms.Button
        Me.Unselect_This_Obj = New System.Windows.Forms.Button
        Me.SelectedObjLabel = New System.Windows.Forms.Label
        Me.GroupBox2 = New System.Windows.Forms.GroupBox
        Me.Option2 = New System.Windows.Forms.RadioButton
        Me.Option1 = New System.Windows.Forms.RadioButton
        Me.Check1 = New System.Windows.Forms.CheckBox
        Me.Check2 = New System.Windows.Forms.CheckBox
        Me.Check3 = New System.Windows.Forms.CheckBox
        Me.Check4 = New System.Windows.Forms.CheckBox
        Me.Check5 = New System.Windows.Forms.CheckBox
        Me.Check6 = New System.Windows.Forms.CheckBox
        Me.NatCombo = New System.Windows.Forms.ComboBox
        Me.PlCombo = New System.Windows.Forms.ComboBox
        Me.AggCombo = New System.Windows.Forms.ComboBox
        Me.ITCombo = New System.Windows.Forms.ComboBox
        Me.SevCombo = New System.Windows.Forms.ComboBox
        Me.Check9 = New System.Windows.Forms.CheckBox
        Me.Flnmetxt = New System.Windows.Forms.Label
        Me.FlnmeBox = New PPSmain.HTextBox
        Me.FLbrowse = New System.Windows.Forms.Button
        Me.Label18 = New System.Windows.Forms.Label
        Me.OptionGroup1.SuspendLayout()
        Me.GroupBox2.SuspendLayout()
        Me.SuspendLayout()
        '
        'btnOK
        '
        '
        'ReportName
        '
        Me.ReportName.Font = New System.Drawing.Font("Microsoft Sans Serif", 12.0!, CType((System.Drawing.FontStyle.Bold Or System.Drawing.FontStyle.Underline), System.Drawing.FontStyle), System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.ReportName.Location = New System.Drawing.Point(19, 11)
        Me.ReportName.Name = "ReportName"
        Me.ReportName.Size = New System.Drawing.Size(753, 24)
        Me.ReportName.TabIndex = 4
        Me.ReportName.Text = "Report Name"
        Me.ReportName.TextAlign = System.Drawing.ContentAlignment.MiddleCenter
        '
        'Label15
        '
        Me.Label15.AutoSize = True
        Me.Label15.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label15.Location = New System.Drawing.Point(14, 483)
        Me.Label15.Name = "Label15"
        Me.Label15.Size = New System.Drawing.Size(108, 13)
        Me.Label15.TabIndex = 5
        Me.Label15.Text = "Additional Conditions:"
        '
        'Label17
        '
        Me.Label17.AutoSize = True
        Me.Label17.Location = New System.Drawing.Point(141, 483)
        Me.Label17.Name = "Label17"
        Me.Label17.Size = New System.Drawing.Size(39, 13)
        Me.Label17.TabIndex = 6
        Me.Label17.Text = "Where"
        '
        'addCondition
        '
        Me.addCondition.Location = New System.Drawing.Point(189, 479)
        Me.addCondition.Name = "addCondition"
        Me.addCondition.Size = New System.Drawing.Size(504, 20)
        Me.addCondition.TabIndex = 7
        '
        'Command1
        '
        Me.Command1.Location = New System.Drawing.Point(705, 478)
        Me.Command1.Name = "Command1"
        Me.Command1.Size = New System.Drawing.Size(75, 23)
        Me.Command1.TabIndex = 8
        Me.Command1.Text = "Build"
        Me.Command1.UseVisualStyleBackColor = True
        Me.Command1.Visible = False
        '
        'Label1
        '
        Me.Label1.AutoSize = True
        Me.Label1.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label1.Location = New System.Drawing.Point(14, 513)
        Me.Label1.Name = "Label1"
        Me.Label1.Size = New System.Drawing.Size(63, 13)
        Me.Label1.TabIndex = 9
        Me.Label1.Text = "Destination:"
        '
        'OptionGroup1
        '
        Me.OptionGroup1.Controls.Add(Me.RadioButton3)
        Me.OptionGroup1.Controls.Add(Me.RadioButton2)
        Me.OptionGroup1.Controls.Add(Me.RadioButton1)
        Me.OptionGroup1.Location = New System.Drawing.Point(90, 499)
        Me.OptionGroup1.Name = "OptionGroup1"
        Me.OptionGroup1.Size = New System.Drawing.Size(200, 41)
        Me.OptionGroup1.TabIndex = 10
        Me.OptionGroup1.TabStop = False
        Me.OptionGroup1.Visible = False
        '
        'RadioButton3
        '
        Me.RadioButton3.AutoSize = True
        Me.RadioButton3.Location = New System.Drawing.Point(129, 16)
        Me.RadioButton3.Name = "RadioButton3"
        Me.RadioButton3.Size = New System.Drawing.Size(41, 17)
        Me.RadioButton3.TabIndex = 2
        Me.RadioButton3.TabStop = True
        Me.RadioButton3.Text = "File"
        Me.RadioButton3.UseVisualStyleBackColor = True
        '
        'RadioButton2
        '
        Me.RadioButton2.AutoSize = True
        Me.RadioButton2.Location = New System.Drawing.Point(64, 16)
        Me.RadioButton2.Name = "RadioButton2"
        Me.RadioButton2.Size = New System.Drawing.Size(59, 17)
        Me.RadioButton2.TabIndex = 1
        Me.RadioButton2.TabStop = True
        Me.RadioButton2.Text = "Screen"
        Me.RadioButton2.UseVisualStyleBackColor = True
        '
        'RadioButton1
        '
        Me.RadioButton1.AutoSize = True
        Me.RadioButton1.Location = New System.Drawing.Point(3, 16)
        Me.RadioButton1.Name = "RadioButton1"
        Me.RadioButton1.Size = New System.Drawing.Size(55, 17)
        Me.RadioButton1.TabIndex = 0
        Me.RadioButton1.TabStop = True
        Me.RadioButton1.Text = "Printer"
        Me.RadioButton1.UseVisualStyleBackColor = True
        '
        'Label19
        '
        Me.Label19.AutoSize = True
        Me.Label19.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label19.Location = New System.Drawing.Point(305, 513)
        Me.Label19.Name = "Label19"
        Me.Label19.Size = New System.Drawing.Size(47, 13)
        Me.Label19.TabIndex = 11
        Me.Label19.Text = "Print To:"
        Me.Label19.Visible = False
        '
        'PrinterSelector
        '
        Me.PrinterSelector.FormattingEnabled = True
        Me.PrinterSelector.Location = New System.Drawing.Point(369, 509)
        Me.PrinterSelector.Name = "PrinterSelector"
        Me.PrinterSelector.Size = New System.Drawing.Size(235, 21)
        Me.PrinterSelector.TabIndex = 12
        Me.PrinterSelector.Visible = False
        '
        'PrintSetup
        '
        Me.PrintSetup.Location = New System.Drawing.Point(618, 509)
        Me.PrintSetup.Name = "PrintSetup"
        Me.PrintSetup.Size = New System.Drawing.Size(162, 23)
        Me.PrintSetup.TabIndex = 13
        Me.PrintSetup.Text = "Printer Setup"
        Me.PrintSetup.UseVisualStyleBackColor = True
        Me.PrintSetup.Visible = False
        '
        'CliText
        '
        Me.CliText.AutoSize = True
        Me.CliText.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.CliText.Location = New System.Drawing.Point(28, 49)
        Me.CliText.Name = "CliText"
        Me.CliText.Size = New System.Drawing.Size(33, 13)
        Me.CliText.TabIndex = 14
        Me.CliText.Text = "Client"
        Me.CliText.Visible = False
        '
        'CliBox
        '
        Me.CliBox.FormattingEnabled = True
        Me.CliBox.Location = New System.Drawing.Point(80, 45)
        Me.CliBox.Name = "CliBox"
        Me.CliBox.Size = New System.Drawing.Size(193, 21)
        Me.CliBox.TabIndex = 15
        Me.CliBox.Visible = False
        '
        'Label4
        '
        Me.Label4.AutoSize = True
        Me.Label4.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label4.Location = New System.Drawing.Point(366, 49)
        Me.Label4.Name = "Label4"
        Me.Label4.Size = New System.Drawing.Size(66, 13)
        Me.Label4.TabIndex = 16
        Me.Label4.Text = "Select Client"
        Me.Label4.Visible = False
        '
        'SelCli
        '
        Me.SelCli.FormattingEnabled = True
        Me.SelCli.Location = New System.Drawing.Point(469, 45)
        Me.SelCli.Name = "SelCli"
        Me.SelCli.Size = New System.Drawing.Size(193, 21)
        Me.SelCli.TabIndex = 17
        Me.SelCli.Visible = False
        '
        'SelStaff
        '
        Me.SelStaff.FormattingEnabled = True
        Me.SelStaff.Location = New System.Drawing.Point(469, 45)
        Me.SelStaff.Name = "SelStaff"
        Me.SelStaff.Size = New System.Drawing.Size(193, 21)
        Me.SelStaff.TabIndex = 21
        Me.SelStaff.Visible = False
        '
        'Label6
        '
        Me.Label6.AutoSize = True
        Me.Label6.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label6.Location = New System.Drawing.Point(366, 49)
        Me.Label6.Name = "Label6"
        Me.Label6.Size = New System.Drawing.Size(62, 13)
        Me.Label6.TabIndex = 20
        Me.Label6.Text = "Select Staff"
        Me.Label6.Visible = False
        '
        'StaffBox
        '
        Me.StaffBox.FormattingEnabled = True
        Me.StaffBox.Location = New System.Drawing.Point(80, 45)
        Me.StaffBox.Name = "StaffBox"
        Me.StaffBox.Size = New System.Drawing.Size(193, 21)
        Me.StaffBox.TabIndex = 19
        Me.StaffBox.Visible = False
        '
        'StaffTxt
        '
        Me.StaffTxt.AutoSize = True
        Me.StaffTxt.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.StaffTxt.Location = New System.Drawing.Point(28, 49)
        Me.StaffTxt.Name = "StaffTxt"
        Me.StaffTxt.Size = New System.Drawing.Size(29, 13)
        Me.StaffTxt.TabIndex = 18
        Me.StaffTxt.Text = "Staff"
        Me.StaffTxt.Visible = False
        '
        'SelDom
        '
        Me.SelDom.FormattingEnabled = True
        Me.SelDom.Location = New System.Drawing.Point(469, 45)
        Me.SelDom.Name = "SelDom"
        Me.SelDom.Size = New System.Drawing.Size(193, 21)
        Me.SelDom.TabIndex = 25
        Me.SelDom.Visible = False
        '
        'Label13
        '
        Me.Label13.AutoSize = True
        Me.Label13.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label13.Location = New System.Drawing.Point(366, 49)
        Me.Label13.Name = "Label13"
        Me.Label13.Size = New System.Drawing.Size(76, 13)
        Me.Label13.TabIndex = 24
        Me.Label13.Text = "Select Domain"
        Me.Label13.Visible = False
        '
        'DomBox
        '
        Me.DomBox.FormattingEnabled = True
        Me.DomBox.Location = New System.Drawing.Point(80, 45)
        Me.DomBox.Name = "DomBox"
        Me.DomBox.Size = New System.Drawing.Size(193, 21)
        Me.DomBox.TabIndex = 23
        Me.DomBox.Visible = False
        '
        'Label9
        '
        Me.Label9.AutoSize = True
        Me.Label9.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label9.Location = New System.Drawing.Point(28, 49)
        Me.Label9.Name = "Label9"
        Me.Label9.Size = New System.Drawing.Size(43, 13)
        Me.Label9.TabIndex = 22
        Me.Label9.Text = "Domain"
        Me.Label9.Visible = False
        '
        'Label7
        '
        Me.Label7.AutoSize = True
        Me.Label7.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label7.Location = New System.Drawing.Point(28, 76)
        Me.Label7.Name = "Label7"
        Me.Label7.Size = New System.Drawing.Size(52, 13)
        Me.Label7.TabIndex = 26
        Me.Label7.Text = "Objective"
        Me.Label7.Visible = False
        '
        'Label21
        '
        Me.Label21.AutoSize = True
        Me.Label21.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label21.Location = New System.Drawing.Point(28, 76)
        Me.Label21.Name = "Label21"
        Me.Label21.Size = New System.Drawing.Size(53, 13)
        Me.Label21.TabIndex = 27
        Me.Label21.Text = "Care Plan"
        Me.Label21.Visible = False
        '
        'Label5
        '
        Me.Label5.AutoSize = True
        Me.Label5.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label5.Location = New System.Drawing.Point(28, 76)
        Me.Label5.Name = "Label5"
        Me.Label5.Size = New System.Drawing.Size(81, 13)
        Me.Label5.TabIndex = 28
        Me.Label5.Text = "Select Location"
        Me.Label5.Visible = False
        '
        'Label10
        '
        Me.Label10.AutoSize = True
        Me.Label10.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label10.Location = New System.Drawing.Point(28, 76)
        Me.Label10.Name = "Label10"
        Me.Label10.Size = New System.Drawing.Size(53, 13)
        Me.Label10.TabIndex = 29
        Me.Label10.Text = "Keywords"
        Me.Label10.Visible = False
        '
        'LoCombo
        '
        Me.LoCombo.FormattingEnabled = True
        Me.LoCombo.Location = New System.Drawing.Point(134, 72)
        Me.LoCombo.Name = "LoCombo"
        Me.LoCombo.Size = New System.Drawing.Size(193, 21)
        Me.LoCombo.TabIndex = 30
        Me.LoCombo.Visible = False
        '
        'KeyBox
        '
        Me.KeyBox.FormattingEnabled = True
        Me.KeyBox.Location = New System.Drawing.Point(97, 72)
        Me.KeyBox.Name = "KeyBox"
        Me.KeyBox.Size = New System.Drawing.Size(193, 21)
        Me.KeyBox.TabIndex = 31
        Me.KeyBox.Visible = False
        '
        'ObjBox
        '
        Me.ObjBox.FormattingEnabled = True
        Me.ObjBox.Location = New System.Drawing.Point(97, 72)
        Me.ObjBox.Name = "ObjBox"
        Me.ObjBox.Size = New System.Drawing.Size(193, 21)
        Me.ObjBox.TabIndex = 32
        Me.ObjBox.Visible = False
        '
        'PlanBox
        '
        Me.PlanBox.FormattingEnabled = True
        Me.PlanBox.Location = New System.Drawing.Point(97, 72)
        Me.PlanBox.Name = "PlanBox"
        Me.PlanBox.Size = New System.Drawing.Size(193, 21)
        Me.PlanBox.TabIndex = 33
        Me.PlanBox.Visible = False
        '
        'Label8
        '
        Me.Label8.AutoSize = True
        Me.Label8.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label8.Location = New System.Drawing.Point(366, 76)
        Me.Label8.Name = "Label8"
        Me.Label8.Size = New System.Drawing.Size(85, 13)
        Me.Label8.TabIndex = 34
        Me.Label8.Text = "Select Objective"
        Me.Label8.Visible = False
        '
        'Label20
        '
        Me.Label20.AutoSize = True
        Me.Label20.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label20.Location = New System.Drawing.Point(366, 76)
        Me.Label20.Name = "Label20"
        Me.Label20.Size = New System.Drawing.Size(86, 13)
        Me.Label20.TabIndex = 35
        Me.Label20.Text = "Select Care Plan"
        Me.Label20.Visible = False
        '
        'Label11
        '
        Me.Label11.AutoSize = True
        Me.Label11.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label11.Location = New System.Drawing.Point(366, 76)
        Me.Label11.Name = "Label11"
        Me.Label11.Size = New System.Drawing.Size(76, 13)
        Me.Label11.TabIndex = 36
        Me.Label11.Text = "Enter Keyword"
        Me.Label11.Visible = False
        '
        'PlanCombo
        '
        Me.PlanCombo.FormattingEnabled = True
        Me.PlanCombo.Location = New System.Drawing.Point(100, 72)
        Me.PlanCombo.Name = "PlanCombo"
        Me.PlanCombo.Size = New System.Drawing.Size(193, 108)
        Me.PlanCombo.TabIndex = 37
        Me.PlanCombo.Visible = False
        '
        'RevisionCombo
        '
        Me.RevisionCombo.FormattingEnabled = True
        Me.RevisionCombo.Location = New System.Drawing.Point(469, 72)
        Me.RevisionCombo.Name = "RevisionCombo"
        Me.RevisionCombo.Size = New System.Drawing.Size(193, 108)
        Me.RevisionCombo.TabIndex = 38
        Me.RevisionCombo.Visible = False
        '
        'SelObj
        '
        Me.SelObj.FormattingEnabled = True
        Me.SelObj.Location = New System.Drawing.Point(469, 72)
        Me.SelObj.Name = "SelObj"
        Me.SelObj.Size = New System.Drawing.Size(193, 21)
        Me.SelObj.TabIndex = 39
        Me.SelObj.Visible = False
        '
        'SelPlan
        '
        Me.SelPlan.FormattingEnabled = True
        Me.SelPlan.Location = New System.Drawing.Point(469, 72)
        Me.SelPlan.Name = "SelPlan"
        Me.SelPlan.Size = New System.Drawing.Size(193, 21)
        Me.SelPlan.TabIndex = 40
        Me.SelPlan.Visible = False
        '
        'KeyText
        '
        Me.KeyText.Location = New System.Drawing.Point(469, 72)
        Me.KeyText.Name = "KeyText"
        Me.KeyText.Size = New System.Drawing.Size(189, 20)
        Me.KeyText.TabIndex = 41
        Me.KeyText.Visible = False
        '
        'Label12
        '
        Me.Label12.AutoSize = True
        Me.Label12.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label12.Location = New System.Drawing.Point(28, 103)
        Me.Label12.Name = "Label12"
        Me.Label12.Size = New System.Drawing.Size(51, 13)
        Me.Label12.TabIndex = 42
        Me.Label12.Text = "Programs"
        Me.Label12.Visible = False
        '
        'Label2
        '
        Me.Label2.AutoSize = True
        Me.Label2.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label2.Location = New System.Drawing.Point(28, 103)
        Me.Label2.Name = "Label2"
        Me.Label2.Size = New System.Drawing.Size(39, 13)
        Me.Label2.TabIndex = 43
        Me.Label2.Text = "Label2"
        Me.Label2.Visible = False
        '
        'ProgBox
        '
        Me.ProgBox.FormattingEnabled = True
        Me.ProgBox.Location = New System.Drawing.Point(97, 99)
        Me.ProgBox.Name = "ProgBox"
        Me.ProgBox.Size = New System.Drawing.Size(193, 21)
        Me.ProgBox.TabIndex = 44
        Me.ProgBox.Visible = False
        '
        'Label16
        '
        Me.Label16.AutoSize = True
        Me.Label16.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label16.Location = New System.Drawing.Point(366, 103)
        Me.Label16.Name = "Label16"
        Me.Label16.Size = New System.Drawing.Size(79, 13)
        Me.Label16.TabIndex = 45
        Me.Label16.Text = "Select Program"
        Me.Label16.Visible = False
        '
        'SelProg
        '
        Me.SelProg.FormattingEnabled = True
        Me.SelProg.Location = New System.Drawing.Point(469, 99)
        Me.SelProg.Name = "SelProg"
        Me.SelProg.Size = New System.Drawing.Size(193, 21)
        Me.SelProg.TabIndex = 46
        Me.SelProg.Visible = False
        '
        'Label23
        '
        Me.Label23.AutoSize = True
        Me.Label23.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label23.Location = New System.Drawing.Point(366, 103)
        Me.Label23.Name = "Label23"
        Me.Label23.Size = New System.Drawing.Size(70, 13)
        Me.Label23.TabIndex = 47
        Me.Label23.Text = "Created Date"
        Me.Label23.Visible = False
        '
        'DateTo
        '
        Me.DateTo.Format = System.Windows.Forms.DateTimePickerFormat.[Short]
        Me.DateTo.Location = New System.Drawing.Point(368, 101)
        Me.DateTo.Name = "DateTo"
        Me.DateTo.Size = New System.Drawing.Size(99, 20)
        Me.DateTo.TabIndex = 48
        Me.DateTo.Visible = False
        '
        'Label22
        '
        Me.Label22.AutoSize = True
        Me.Label22.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label22.Location = New System.Drawing.Point(105, 103)
        Me.Label22.Name = "Label22"
        Me.Label22.Size = New System.Drawing.Size(79, 13)
        Me.Label22.TabIndex = 49
        Me.Label22.Text = "Document Title"
        Me.Label22.Visible = False
        '
        'DateFrom
        '
        Me.DateFrom.Format = System.Windows.Forms.DateTimePickerFormat.[Short]
        Me.DateFrom.Location = New System.Drawing.Point(100, 101)
        Me.DateFrom.Name = "DateFrom"
        Me.DateFrom.Size = New System.Drawing.Size(99, 20)
        Me.DateFrom.TabIndex = 50
        Me.DateFrom.Visible = False
        '
        'Label3
        '
        Me.Label3.AutoSize = True
        Me.Label3.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label3.Location = New System.Drawing.Point(263, 103)
        Me.Label3.Name = "Label3"
        Me.Label3.Size = New System.Drawing.Size(50, 13)
        Me.Label3.TabIndex = 51
        Me.Label3.Text = "Thgough" & Global.Microsoft.VisualBasic.ChrW(13) & Global.Microsoft.VisualBasic.ChrW(10)
        Me.Label3.Visible = False
        '
        'ReviewCombo
        '
        Me.ReviewCombo.FormattingEnabled = True
        Me.ReviewCombo.Location = New System.Drawing.Point(102, 131)
        Me.ReviewCombo.Name = "ReviewCombo"
        Me.ReviewCombo.Size = New System.Drawing.Size(299, 173)
        Me.ReviewCombo.TabIndex = 52
        Me.ReviewCombo.Visible = False
        '
        'LuCombo
        '
        Me.LuCombo.FormattingEnabled = True
        Me.LuCombo.Location = New System.Drawing.Point(241, 285)
        Me.LuCombo.Name = "LuCombo"
        Me.LuCombo.Size = New System.Drawing.Size(193, 21)
        Me.LuCombo.TabIndex = 53
        Me.LuCombo.Visible = False
        '
        'Check7
        '
        Me.Check7.AutoSize = True
        Me.Check7.Location = New System.Drawing.Point(31, 135)
        Me.Check7.Name = "Check7"
        Me.Check7.Size = New System.Drawing.Size(149, 17)
        Me.Check7.TabIndex = 54
        Me.Check7.Text = "Fill in dates from Schedule"
        Me.Check7.UseVisualStyleBackColor = True
        Me.Check7.Visible = False
        '
        'Check8
        '
        Me.Check8.AutoSize = True
        Me.Check8.Location = New System.Drawing.Point(31, 163)
        Me.Check8.Name = "Check8"
        Me.Check8.Size = New System.Drawing.Size(128, 17)
        Me.Check8.TabIndex = 55
        Me.Check8.Text = "Print Objective Listing"
        Me.Check8.UseVisualStyleBackColor = True
        Me.Check8.Visible = False
        '
        'Label14
        '
        Me.Label14.AutoSize = True
        Me.Label14.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label14.Location = New System.Drawing.Point(28, 193)
        Me.Label14.Name = "Label14"
        Me.Label14.Size = New System.Drawing.Size(269, 13)
        Me.Label14.TabIndex = 56
        Me.Label14.Text = "A plan has already been generated from this plan folder:"
        Me.Label14.Visible = False
        '
        'Unselected_Obj
        '
        Me.Unselected_Obj.FormattingEnabled = True
        Me.Unselected_Obj.Location = New System.Drawing.Point(388, 72)
        Me.Unselected_Obj.Name = "Unselected_Obj"
        Me.Unselected_Obj.Size = New System.Drawing.Size(172, 212)
        Me.Unselected_Obj.TabIndex = 57
        Me.Unselected_Obj.Visible = False
        '
        'Selected_Obj
        '
        Me.Selected_Obj.FormattingEnabled = True
        Me.Selected_Obj.Location = New System.Drawing.Point(606, 72)
        Me.Selected_Obj.Name = "Selected_Obj"
        Me.Selected_Obj.Size = New System.Drawing.Size(173, 212)
        Me.Selected_Obj.TabIndex = 58
        Me.Selected_Obj.Visible = False
        '
        'Select_This_Obj
        '
        Me.Select_This_Obj.Font = New System.Drawing.Font("Microsoft Sans Serif", 18.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Select_This_Obj.Location = New System.Drawing.Point(566, 73)
        Me.Select_This_Obj.Name = "Select_This_Obj"
        Me.Select_This_Obj.Size = New System.Drawing.Size(35, 31)
        Me.Select_This_Obj.TabIndex = 59
        Me.Select_This_Obj.Text = ">"
        Me.Select_This_Obj.UseVisualStyleBackColor = True
        Me.Select_This_Obj.Visible = False
        '
        'Unselect_This_Obj
        '
        Me.Unselect_This_Obj.Font = New System.Drawing.Font("Microsoft Sans Serif", 18.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Unselect_This_Obj.Location = New System.Drawing.Point(567, 114)
        Me.Unselect_This_Obj.Name = "Unselect_This_Obj"
        Me.Unselect_This_Obj.Size = New System.Drawing.Size(35, 31)
        Me.Unselect_This_Obj.TabIndex = 60
        Me.Unselect_This_Obj.Text = "<"
        Me.Unselect_This_Obj.UseVisualStyleBackColor = True
        Me.Unselect_This_Obj.Visible = False
        '
        'SelectedObjLabel
        '
        Me.SelectedObjLabel.AutoSize = True
        Me.SelectedObjLabel.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, CType((System.Drawing.FontStyle.Italic Or System.Drawing.FontStyle.Underline), System.Drawing.FontStyle), System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.SelectedObjLabel.Location = New System.Drawing.Point(710, 56)
        Me.SelectedObjLabel.Name = "SelectedObjLabel"
        Me.SelectedObjLabel.Size = New System.Drawing.Size(55, 13)
        Me.SelectedObjLabel.TabIndex = 61
        Me.SelectedObjLabel.Text = "(Selected)"
        Me.SelectedObjLabel.Visible = False
        '
        'GroupBox2
        '
        Me.GroupBox2.Controls.Add(Me.Option2)
        Me.GroupBox2.Controls.Add(Me.Option1)
        Me.GroupBox2.Location = New System.Drawing.Point(31, 220)
        Me.GroupBox2.Name = "GroupBox2"
        Me.GroupBox2.Size = New System.Drawing.Size(338, 36)
        Me.GroupBox2.TabIndex = 62
        Me.GroupBox2.TabStop = False
        Me.GroupBox2.Visible = False
        '
        'Option2
        '
        Me.Option2.AutoSize = True
        Me.Option2.Location = New System.Drawing.Point(156, 12)
        Me.Option2.Name = "Option2"
        Me.Option2.Size = New System.Drawing.Size(138, 17)
        Me.Option2.TabIndex = 1
        Me.Option2.TabStop = True
        Me.Option2.Text = "Overwrite with new plan"
        Me.Option2.UseVisualStyleBackColor = True
        '
        'Option1
        '
        Me.Option1.AutoSize = True
        Me.Option1.Location = New System.Drawing.Point(11, 12)
        Me.Option1.Name = "Option1"
        Me.Option1.Size = New System.Drawing.Size(114, 17)
        Me.Option1.TabIndex = 0
        Me.Option1.TabStop = True
        Me.Option1.Text = "Open Existing Plan"
        Me.Option1.UseVisualStyleBackColor = True
        '
        'Check1
        '
        Me.Check1.AutoSize = True
        Me.Check1.Location = New System.Drawing.Point(31, 287)
        Me.Check1.Name = "Check1"
        Me.Check1.Size = New System.Drawing.Size(156, 17)
        Me.Check1.TabIndex = 63
        Me.Check1.Text = "Show Entries for Living Unit"
        Me.Check1.UseVisualStyleBackColor = True
        Me.Check1.Visible = False
        '
        'Check2
        '
        Me.Check2.AutoSize = True
        Me.Check2.Location = New System.Drawing.Point(31, 312)
        Me.Check2.Name = "Check2"
        Me.Check2.Size = New System.Drawing.Size(138, 17)
        Me.Check2.TabIndex = 64
        Me.Check2.Text = "Show Entries for Nature"
        Me.Check2.UseVisualStyleBackColor = True
        Me.Check2.Visible = False
        '
        'Check3
        '
        Me.Check3.AutoSize = True
        Me.Check3.Location = New System.Drawing.Point(31, 337)
        Me.Check3.Name = "Check3"
        Me.Check3.Size = New System.Drawing.Size(133, 17)
        Me.Check3.TabIndex = 65
        Me.Check3.Text = "Show Entries for Place"
        Me.Check3.UseVisualStyleBackColor = True
        Me.Check3.Visible = False
        '
        'Check4
        '
        Me.Check4.AutoSize = True
        Me.Check4.Location = New System.Drawing.Point(31, 363)
        Me.Check4.Name = "Check4"
        Me.Check4.Size = New System.Drawing.Size(153, 17)
        Me.Check4.TabIndex = 66
        Me.Check4.Text = "Show Entries for Aggressor"
        Me.Check4.UseVisualStyleBackColor = True
        Me.Check4.Visible = False
        '
        'Check5
        '
        Me.Check5.AutoSize = True
        Me.Check5.Location = New System.Drawing.Point(31, 388)
        Me.Check5.Name = "Check5"
        Me.Check5.Size = New System.Drawing.Size(158, 17)
        Me.Check5.TabIndex = 67
        Me.Check5.Text = "Show Entries for Injury Type"
        Me.Check5.UseVisualStyleBackColor = True
        Me.Check5.Visible = False
        '
        'Check6
        '
        Me.Check6.AutoSize = True
        Me.Check6.Location = New System.Drawing.Point(31, 415)
        Me.Check6.Name = "Check6"
        Me.Check6.Size = New System.Drawing.Size(144, 17)
        Me.Check6.TabIndex = 68
        Me.Check6.Text = "Show Entries for Severity"
        Me.Check6.UseVisualStyleBackColor = True
        Me.Check6.Visible = False
        '
        'NatCombo
        '
        Me.NatCombo.FormattingEnabled = True
        Me.NatCombo.Location = New System.Drawing.Point(241, 310)
        Me.NatCombo.Name = "NatCombo"
        Me.NatCombo.Size = New System.Drawing.Size(193, 21)
        Me.NatCombo.TabIndex = 69
        Me.NatCombo.Visible = False
        '
        'PlCombo
        '
        Me.PlCombo.FormattingEnabled = True
        Me.PlCombo.Location = New System.Drawing.Point(241, 335)
        Me.PlCombo.Name = "PlCombo"
        Me.PlCombo.Size = New System.Drawing.Size(193, 21)
        Me.PlCombo.TabIndex = 70
        Me.PlCombo.Visible = False
        '
        'AggCombo
        '
        Me.AggCombo.FormattingEnabled = True
        Me.AggCombo.Location = New System.Drawing.Point(241, 361)
        Me.AggCombo.Name = "AggCombo"
        Me.AggCombo.Size = New System.Drawing.Size(193, 21)
        Me.AggCombo.TabIndex = 71
        Me.AggCombo.Visible = False
        '
        'ITCombo
        '
        Me.ITCombo.FormattingEnabled = True
        Me.ITCombo.Location = New System.Drawing.Point(241, 386)
        Me.ITCombo.Name = "ITCombo"
        Me.ITCombo.Size = New System.Drawing.Size(193, 21)
        Me.ITCombo.TabIndex = 72
        Me.ITCombo.Visible = False
        '
        'SevCombo
        '
        Me.SevCombo.FormattingEnabled = True
        Me.SevCombo.Location = New System.Drawing.Point(241, 411)
        Me.SevCombo.Name = "SevCombo"
        Me.SevCombo.Size = New System.Drawing.Size(193, 21)
        Me.SevCombo.TabIndex = 73
        Me.SevCombo.Visible = False
        '
        'Check9
        '
        Me.Check9.AutoSize = True
        Me.Check9.Location = New System.Drawing.Point(31, 440)
        Me.Check9.Name = "Check9"
        Me.Check9.Size = New System.Drawing.Size(160, 17)
        Me.Check9.TabIndex = 74
        Me.Check9.Text = "Include Discharged People?"
        Me.Check9.UseVisualStyleBackColor = True
        Me.Check9.Visible = False
        '
        'Flnmetxt
        '
        Me.Flnmetxt.AutoSize = True
        Me.Flnmetxt.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Flnmetxt.Location = New System.Drawing.Point(14, 546)
        Me.Flnmetxt.Name = "Flnmetxt"
        Me.Flnmetxt.Size = New System.Drawing.Size(57, 13)
        Me.Flnmetxt.TabIndex = 75
        Me.Flnmetxt.Text = "File Name:"
        Me.Flnmetxt.Visible = False
        '
        'FlnmeBox
        '
        Me.FlnmeBox.Location = New System.Drawing.Point(89, 544)
        Me.FlnmeBox.Name = "FlnmeBox"
        Me.FlnmeBox.Size = New System.Drawing.Size(224, 20)
        Me.FlnmeBox.TabIndex = 76
        Me.FlnmeBox.Visible = False
        '
        'FLbrowse
        '
        Me.FLbrowse.Location = New System.Drawing.Point(339, 541)
        Me.FLbrowse.Name = "FLbrowse"
        Me.FLbrowse.Size = New System.Drawing.Size(75, 23)
        Me.FLbrowse.TabIndex = 77
        Me.FLbrowse.Text = "Browse"
        Me.FLbrowse.UseVisualStyleBackColor = True
        Me.FLbrowse.Visible = False
        '
        'Label18
        '
        Me.Label18.AutoSize = True
        Me.Label18.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label18.Location = New System.Drawing.Point(85, 515)
        Me.Label18.Name = "Label18"
        Me.Label18.Size = New System.Drawing.Size(219, 13)
        Me.Label18.TabIndex = 79
        Me.Label18.Text = "Report will be opened in your word processor"
        '
        'ReportScreen
        '
        Me.ClientSize = New System.Drawing.Size(794, 568)
        Me.Controls.Add(Me.Label18)
        Me.Controls.Add(Me.OptionGroup1)
        Me.Controls.Add(Me.FLbrowse)
        Me.Controls.Add(Me.FlnmeBox)
        Me.Controls.Add(Me.Flnmetxt)
        Me.Controls.Add(Me.Check9)
        Me.Controls.Add(Me.SevCombo)
        Me.Controls.Add(Me.ITCombo)
        Me.Controls.Add(Me.AggCombo)
        Me.Controls.Add(Me.PlCombo)
        Me.Controls.Add(Me.NatCombo)
        Me.Controls.Add(Me.Check6)
        Me.Controls.Add(Me.Check5)
        Me.Controls.Add(Me.Check4)
        Me.Controls.Add(Me.Check3)
        Me.Controls.Add(Me.Check2)
        Me.Controls.Add(Me.Check1)
        Me.Controls.Add(Me.GroupBox2)
        Me.Controls.Add(Me.SelectedObjLabel)
        Me.Controls.Add(Me.Unselect_This_Obj)
        Me.Controls.Add(Me.Select_This_Obj)
        Me.Controls.Add(Me.Selected_Obj)
        Me.Controls.Add(Me.Unselected_Obj)
        Me.Controls.Add(Me.Label14)
        Me.Controls.Add(Me.Check8)
        Me.Controls.Add(Me.Check7)
        Me.Controls.Add(Me.LuCombo)
        Me.Controls.Add(Me.ReviewCombo)
        Me.Controls.Add(Me.Label3)
        Me.Controls.Add(Me.DateFrom)
        Me.Controls.Add(Me.Label22)
        Me.Controls.Add(Me.DateTo)
        Me.Controls.Add(Me.Label23)
        Me.Controls.Add(Me.SelProg)
        Me.Controls.Add(Me.Label16)
        Me.Controls.Add(Me.ProgBox)
        Me.Controls.Add(Me.Label2)
        Me.Controls.Add(Me.Label12)
        Me.Controls.Add(Me.KeyText)
        Me.Controls.Add(Me.SelPlan)
        Me.Controls.Add(Me.SelObj)
        Me.Controls.Add(Me.RevisionCombo)
        Me.Controls.Add(Me.PlanCombo)
        Me.Controls.Add(Me.Label11)
        Me.Controls.Add(Me.Label20)
        Me.Controls.Add(Me.Label8)
        Me.Controls.Add(Me.PlanBox)
        Me.Controls.Add(Me.ObjBox)
        Me.Controls.Add(Me.KeyBox)
        Me.Controls.Add(Me.LoCombo)
        Me.Controls.Add(Me.Label10)
        Me.Controls.Add(Me.Label5)
        Me.Controls.Add(Me.Label21)
        Me.Controls.Add(Me.Label7)
        Me.Controls.Add(Me.SelDom)
        Me.Controls.Add(Me.Label13)
        Me.Controls.Add(Me.Label9)
        Me.Controls.Add(Me.SelStaff)
        Me.Controls.Add(Me.Label6)
        Me.Controls.Add(Me.StaffBox)
        Me.Controls.Add(Me.StaffTxt)
        Me.Controls.Add(Me.SelCli)
        Me.Controls.Add(Me.Label4)
        Me.Controls.Add(Me.CliBox)
        Me.Controls.Add(Me.CliText)
        Me.Controls.Add(Me.PrintSetup)
        Me.Controls.Add(Me.PrinterSelector)
        Me.Controls.Add(Me.Label19)
        Me.Controls.Add(Me.Label1)
        Me.Controls.Add(Me.Command1)
        Me.Controls.Add(Me.addCondition)
        Me.Controls.Add(Me.Label17)
        Me.Controls.Add(Me.Label15)
        Me.Controls.Add(Me.ReportName)
        Me.Controls.Add(Me.DomBox)
        Me.Name = "ReportScreen"
        Me.Text = "The Personal Planning System"
        Me.Controls.SetChildIndex(Me.DomBox, 0)
        Me.Controls.SetChildIndex(Me.ReportName, 0)
        Me.Controls.SetChildIndex(Me.Label15, 0)
        Me.Controls.SetChildIndex(Me.Label17, 0)
        Me.Controls.SetChildIndex(Me.addCondition, 0)
        Me.Controls.SetChildIndex(Me.Command1, 0)
        Me.Controls.SetChildIndex(Me.btnOK, 0)
        Me.Controls.SetChildIndex(Me.btnCancel, 0)
        Me.Controls.SetChildIndex(Me.btnApply, 0)
        Me.Controls.SetChildIndex(Me.btnSpellChkr, 0)
        Me.Controls.SetChildIndex(Me.Label1, 0)
        Me.Controls.SetChildIndex(Me.Label19, 0)
        Me.Controls.SetChildIndex(Me.PrinterSelector, 0)
        Me.Controls.SetChildIndex(Me.PrintSetup, 0)
        Me.Controls.SetChildIndex(Me.CliText, 0)
        Me.Controls.SetChildIndex(Me.CliBox, 0)
        Me.Controls.SetChildIndex(Me.Label4, 0)
        Me.Controls.SetChildIndex(Me.SelCli, 0)
        Me.Controls.SetChildIndex(Me.StaffTxt, 0)
        Me.Controls.SetChildIndex(Me.StaffBox, 0)
        Me.Controls.SetChildIndex(Me.Label6, 0)
        Me.Controls.SetChildIndex(Me.SelStaff, 0)
        Me.Controls.SetChildIndex(Me.Label9, 0)
        Me.Controls.SetChildIndex(Me.Label13, 0)
        Me.Controls.SetChildIndex(Me.SelDom, 0)
        Me.Controls.SetChildIndex(Me.Label7, 0)
        Me.Controls.SetChildIndex(Me.Label21, 0)
        Me.Controls.SetChildIndex(Me.Label5, 0)
        Me.Controls.SetChildIndex(Me.Label10, 0)
        Me.Controls.SetChildIndex(Me.LoCombo, 0)
        Me.Controls.SetChildIndex(Me.KeyBox, 0)
        Me.Controls.SetChildIndex(Me.ObjBox, 0)
        Me.Controls.SetChildIndex(Me.PlanBox, 0)
        Me.Controls.SetChildIndex(Me.Label8, 0)
        Me.Controls.SetChildIndex(Me.Label20, 0)
        Me.Controls.SetChildIndex(Me.Label11, 0)
        Me.Controls.SetChildIndex(Me.PlanCombo, 0)
        Me.Controls.SetChildIndex(Me.RevisionCombo, 0)
        Me.Controls.SetChildIndex(Me.SelObj, 0)
        Me.Controls.SetChildIndex(Me.SelPlan, 0)
        Me.Controls.SetChildIndex(Me.KeyText, 0)
        Me.Controls.SetChildIndex(Me.Label12, 0)
        Me.Controls.SetChildIndex(Me.Label2, 0)
        Me.Controls.SetChildIndex(Me.ProgBox, 0)
        Me.Controls.SetChildIndex(Me.Label16, 0)
        Me.Controls.SetChildIndex(Me.SelProg, 0)
        Me.Controls.SetChildIndex(Me.Label23, 0)
        Me.Controls.SetChildIndex(Me.DateTo, 0)
        Me.Controls.SetChildIndex(Me.Label22, 0)
        Me.Controls.SetChildIndex(Me.DateFrom, 0)
        Me.Controls.SetChildIndex(Me.Label3, 0)
        Me.Controls.SetChildIndex(Me.ReviewCombo, 0)
        Me.Controls.SetChildIndex(Me.LuCombo, 0)
        Me.Controls.SetChildIndex(Me.Check7, 0)
        Me.Controls.SetChildIndex(Me.Check8, 0)
        Me.Controls.SetChildIndex(Me.Label14, 0)
        Me.Controls.SetChildIndex(Me.Unselected_Obj, 0)
        Me.Controls.SetChildIndex(Me.Selected_Obj, 0)
        Me.Controls.SetChildIndex(Me.Select_This_Obj, 0)
        Me.Controls.SetChildIndex(Me.Unselect_This_Obj, 0)
        Me.Controls.SetChildIndex(Me.SelectedObjLabel, 0)
        Me.Controls.SetChildIndex(Me.GroupBox2, 0)
        Me.Controls.SetChildIndex(Me.Check1, 0)
        Me.Controls.SetChildIndex(Me.Check2, 0)
        Me.Controls.SetChildIndex(Me.Check3, 0)
        Me.Controls.SetChildIndex(Me.Check4, 0)
        Me.Controls.SetChildIndex(Me.Check5, 0)
        Me.Controls.SetChildIndex(Me.Check6, 0)
        Me.Controls.SetChildIndex(Me.NatCombo, 0)
        Me.Controls.SetChildIndex(Me.PlCombo, 0)
        Me.Controls.SetChildIndex(Me.AggCombo, 0)
        Me.Controls.SetChildIndex(Me.ITCombo, 0)
        Me.Controls.SetChildIndex(Me.SevCombo, 0)
        Me.Controls.SetChildIndex(Me.Check9, 0)
        Me.Controls.SetChildIndex(Me.Flnmetxt, 0)
        Me.Controls.SetChildIndex(Me.FlnmeBox, 0)
        Me.Controls.SetChildIndex(Me.FLbrowse, 0)
        Me.Controls.SetChildIndex(Me.OptionGroup1, 0)
        Me.Controls.SetChildIndex(Me.Label18, 0)
        Me.OptionGroup1.ResumeLayout(False)
        Me.OptionGroup1.PerformLayout()
        Me.GroupBox2.ResumeLayout(False)
        Me.GroupBox2.PerformLayout()
        Me.ResumeLayout(False)
        Me.PerformLayout()

    End Sub
    Friend WithEvents ReportName As System.Windows.Forms.Label
    Friend WithEvents Label15 As System.Windows.Forms.Label
    Friend WithEvents Label17 As System.Windows.Forms.Label
    Friend WithEvents addCondition As PPSmain.HTextBox
    Friend WithEvents Command1 As System.Windows.Forms.Button
    Friend WithEvents Label1 As System.Windows.Forms.Label
    Friend WithEvents OptionGroup1 As System.Windows.Forms.GroupBox
    Friend WithEvents RadioButton3 As System.Windows.Forms.RadioButton
    Friend WithEvents RadioButton2 As System.Windows.Forms.RadioButton
    Friend WithEvents RadioButton1 As System.Windows.Forms.RadioButton
    Friend WithEvents Label19 As System.Windows.Forms.Label
    Friend WithEvents PrinterSelector As System.Windows.Forms.ComboBox
    Friend WithEvents PrintSetup As System.Windows.Forms.Button
    Friend WithEvents CliText As System.Windows.Forms.Label
    Public WithEvents CliBox As System.Windows.Forms.ComboBox
    Friend WithEvents Label4 As System.Windows.Forms.Label
    Friend WithEvents SelCli As System.Windows.Forms.ComboBox
    Friend WithEvents SelStaff As System.Windows.Forms.ComboBox
    Friend WithEvents Label6 As System.Windows.Forms.Label
    Friend WithEvents StaffBox As System.Windows.Forms.ComboBox
    Friend WithEvents StaffTxt As System.Windows.Forms.Label
    Friend WithEvents SelDom As System.Windows.Forms.ComboBox
    Friend WithEvents Label13 As System.Windows.Forms.Label
    Friend WithEvents DomBox As System.Windows.Forms.ComboBox
    Friend WithEvents Label9 As System.Windows.Forms.Label
    Friend WithEvents Label7 As System.Windows.Forms.Label
    Friend WithEvents Label21 As System.Windows.Forms.Label
    Friend WithEvents Label5 As System.Windows.Forms.Label
    Friend WithEvents Label10 As System.Windows.Forms.Label
    Friend WithEvents LoCombo As System.Windows.Forms.ComboBox
    Friend WithEvents KeyBox As System.Windows.Forms.ComboBox
    Friend WithEvents ObjBox As System.Windows.Forms.ComboBox
    Friend WithEvents PlanBox As System.Windows.Forms.ComboBox
    Friend WithEvents Label8 As System.Windows.Forms.Label
    Friend WithEvents Label20 As System.Windows.Forms.Label
    Friend WithEvents Label11 As System.Windows.Forms.Label
    Friend WithEvents PlanCombo As System.Windows.Forms.ListBox
    Friend WithEvents RevisionCombo As System.Windows.Forms.ListBox
    Friend WithEvents SelObj As System.Windows.Forms.ComboBox
    Friend WithEvents SelPlan As System.Windows.Forms.ComboBox
    Friend WithEvents KeyText As PPSmain.HTextBox
    Friend WithEvents Label12 As System.Windows.Forms.Label
    Friend WithEvents Label2 As System.Windows.Forms.Label
    Friend WithEvents ProgBox As System.Windows.Forms.ComboBox
    Friend WithEvents Label16 As System.Windows.Forms.Label
    Friend WithEvents SelProg As System.Windows.Forms.ComboBox
    Friend WithEvents Label23 As System.Windows.Forms.Label
    Public WithEvents DateTo As System.Windows.Forms.DateTimePicker
    Friend WithEvents Label22 As System.Windows.Forms.Label
    Public WithEvents DateFrom As System.Windows.Forms.DateTimePicker
    Friend WithEvents Label3 As System.Windows.Forms.Label
    Friend WithEvents ReviewCombo As System.Windows.Forms.ListBox
    Friend WithEvents LuCombo As System.Windows.Forms.ComboBox
    Friend WithEvents Check7 As System.Windows.Forms.CheckBox
    Friend WithEvents Check8 As System.Windows.Forms.CheckBox
    Friend WithEvents Label14 As System.Windows.Forms.Label
    Friend WithEvents Unselected_Obj As System.Windows.Forms.ListBox
    Friend WithEvents Selected_Obj As System.Windows.Forms.ListBox
    Friend WithEvents Select_This_Obj As System.Windows.Forms.Button
    Friend WithEvents Unselect_This_Obj As System.Windows.Forms.Button
    Friend WithEvents SelectedObjLabel As System.Windows.Forms.Label
    Friend WithEvents GroupBox2 As System.Windows.Forms.GroupBox
    Friend WithEvents Option2 As System.Windows.Forms.RadioButton
    Friend WithEvents Option1 As System.Windows.Forms.RadioButton
    Friend WithEvents Check1 As System.Windows.Forms.CheckBox
    Friend WithEvents Check2 As System.Windows.Forms.CheckBox
    Friend WithEvents Check3 As System.Windows.Forms.CheckBox
    Friend WithEvents Check4 As System.Windows.Forms.CheckBox
    Friend WithEvents Check5 As System.Windows.Forms.CheckBox
    Friend WithEvents Check6 As System.Windows.Forms.CheckBox
    Friend WithEvents NatCombo As System.Windows.Forms.ComboBox
    Friend WithEvents PlCombo As System.Windows.Forms.ComboBox
    Friend WithEvents AggCombo As System.Windows.Forms.ComboBox
    Friend WithEvents ITCombo As System.Windows.Forms.ComboBox
    Friend WithEvents SevCombo As System.Windows.Forms.ComboBox
    Friend WithEvents Check9 As System.Windows.Forms.CheckBox
    Friend WithEvents Flnmetxt As System.Windows.Forms.Label
    Friend WithEvents FlnmeBox As PPSmain.HTextBox
    Friend WithEvents FLbrowse As System.Windows.Forms.Button
    Friend WithEvents Label18 As System.Windows.Forms.Label

    Public Sub New()

        ' This call is required by the Windows Form Designer.
        InitializeComponent()

        ' Add any initialization after the InitializeComponent() call.
        'cusBehaviorReportScreen = New cusBehaviorReportScreen

    End Sub
End Class
