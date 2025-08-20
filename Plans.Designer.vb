<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class Plans
    Inherits PPSmain.gForm


    Public Sub New()
        MyBase.New()

        'This call is required by the Windows Form Designer.
        InitializeComponent()

        'Add any initialization after the InitializeComponent() call
        'cusBehaviorPlans = New cusBehaviorPlans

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
    Friend WithEvents g1Cancel As System.Windows.Forms.Button
    Friend WithEvents g1OK As System.Windows.Forms.Button
    Friend WithEvents g1Delete As System.Windows.Forms.Button
    Friend WithEvents g1Edit As System.Windows.Forms.Button
    Friend WithEvents g1Insert As System.Windows.Forms.Button
    Friend WithEvents DataGrid1 As System.Windows.Forms.DataGrid
    Friend WithEvents DataGrid2 As System.Windows.Forms.DataGrid
    Friend WithEvents Text1 As HTextBox
    Friend WithEvents Label1 As System.Windows.Forms.Label
    Friend WithEvents Label2 As System.Windows.Forms.Label
    Friend WithEvents Label3 As System.Windows.Forms.Label
    Friend WithEvents Label4 As System.Windows.Forms.Label
    Friend WithEvents Label5 As System.Windows.Forms.Label
    Friend WithEvents Text2 As HTextBox
    Friend WithEvents Label6 As System.Windows.Forms.Label
    Friend WithEvents Label7 As System.Windows.Forms.Label
    Friend WithEvents Start As System.Windows.Forms.DateTimePicker
    Friend WithEvents Target As System.Windows.Forms.DateTimePicker
    Friend WithEvents Label8 As System.Windows.Forms.Label
    Friend WithEvents Label9 As System.Windows.Forms.Label
    Friend WithEvents Label10 As System.Windows.Forms.Label
    Friend WithEvents Label11 As System.Windows.Forms.Label
    Friend WithEvents Completed As System.Windows.Forms.DateTimePicker
    Friend WithEvents Combo2 As System.Windows.Forms.ComboBox
    Friend WithEvents Spinner1 As System.Windows.Forms.NumericUpDown
    Friend WithEvents Combo3 As System.Windows.Forms.ComboBox
    Friend WithEvents Combo4 As System.Windows.Forms.ComboBox
    Friend WithEvents Edit1 As System.Windows.Forms.TextBox
    Friend WithEvents Edit2 As System.Windows.Forms.TextBox
    Friend WithEvents g2Cancel As System.Windows.Forms.Button
    Friend WithEvents g2ok As System.Windows.Forms.Button
    Friend WithEvents g2Delete As System.Windows.Forms.Button
    Friend WithEvents g2Edit As System.Windows.Forms.Button
    Friend WithEvents g2Insert As System.Windows.Forms.Button
    Friend WithEvents Command1 As System.Windows.Forms.Button
    Friend WithEvents Combo1 As System.Windows.Forms.ComboBox
    Friend WithEvents PickFly1 As System.Windows.Forms.ComboBox
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()
        Dim resources As System.ComponentModel.ComponentResourceManager = New System.ComponentModel.ComponentResourceManager(GetType(Plans))
        Me.g1Cancel = New System.Windows.Forms.Button
        Me.g1OK = New System.Windows.Forms.Button
        Me.g1Delete = New System.Windows.Forms.Button
        Me.g1Edit = New System.Windows.Forms.Button
        Me.g1Insert = New System.Windows.Forms.Button
        Me.DataGrid1 = New System.Windows.Forms.DataGrid
        Me.g2Cancel = New System.Windows.Forms.Button
        Me.g2ok = New System.Windows.Forms.Button
        Me.g2Delete = New System.Windows.Forms.Button
        Me.g2Edit = New System.Windows.Forms.Button
        Me.g2Insert = New System.Windows.Forms.Button
        Me.DataGrid2 = New System.Windows.Forms.DataGrid
        Me.Text1 = New PPSmain.HTextBox
        Me.Label1 = New System.Windows.Forms.Label
        Me.Label2 = New System.Windows.Forms.Label
        Me.Label3 = New System.Windows.Forms.Label
        Me.Label4 = New System.Windows.Forms.Label
        Me.Label5 = New System.Windows.Forms.Label
        Me.Text2 = New PPSmain.HTextBox
        Me.Label6 = New System.Windows.Forms.Label
        Me.Label7 = New System.Windows.Forms.Label
        Me.Start = New System.Windows.Forms.DateTimePicker
        Me.Target = New System.Windows.Forms.DateTimePicker
        Me.Completed = New System.Windows.Forms.DateTimePicker
        Me.Combo1 = New System.Windows.Forms.ComboBox
        Me.PickFly1 = New System.Windows.Forms.ComboBox
        Me.Label8 = New System.Windows.Forms.Label
        Me.Combo2 = New System.Windows.Forms.ComboBox
        Me.Spinner1 = New System.Windows.Forms.NumericUpDown
        Me.Combo3 = New System.Windows.Forms.ComboBox
        Me.Label9 = New System.Windows.Forms.Label
        Me.Combo4 = New System.Windows.Forms.ComboBox
        Me.Command1 = New System.Windows.Forms.Button
        Me.Label10 = New System.Windows.Forms.Label
        Me.Label11 = New System.Windows.Forms.Label
        Me.Edit1 = New System.Windows.Forms.TextBox
        Me.Edit2 = New System.Windows.Forms.TextBox
        CType(Me.DataGrid1, System.ComponentModel.ISupportInitialize).BeginInit()
        CType(Me.DataGrid2, System.ComponentModel.ISupportInitialize).BeginInit()
        CType(Me.Spinner1, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.SuspendLayout()
        '
        'g1Cancel
        '
        Me.g1Cancel.Location = New System.Drawing.Point(392, 113)
        Me.g1Cancel.Name = "g1Cancel"
        Me.g1Cancel.Size = New System.Drawing.Size(88, 24)
        Me.g1Cancel.TabIndex = 35
        Me.g1Cancel.Text = "Cancel"
        '
        'g1OK
        '
        Me.g1OK.Location = New System.Drawing.Point(296, 113)
        Me.g1OK.Name = "g1OK"
        Me.g1OK.Size = New System.Drawing.Size(88, 24)
        Me.g1OK.TabIndex = 34
        Me.g1OK.Text = "OK"
        '
        'g1Delete
        '
        Me.g1Delete.Location = New System.Drawing.Point(208, 113)
        Me.g1Delete.Name = "g1Delete"
        Me.g1Delete.Size = New System.Drawing.Size(88, 24)
        Me.g1Delete.TabIndex = 33
        Me.g1Delete.Text = "Delete"
        '
        'g1Edit
        '
        Me.g1Edit.Location = New System.Drawing.Point(104, 113)
        Me.g1Edit.Name = "g1Edit"
        Me.g1Edit.Size = New System.Drawing.Size(88, 24)
        Me.g1Edit.TabIndex = 32
        Me.g1Edit.Text = "Edit"
        '
        'g1Insert
        '
        Me.g1Insert.Location = New System.Drawing.Point(8, 113)
        Me.g1Insert.Name = "g1Insert"
        Me.g1Insert.Size = New System.Drawing.Size(88, 24)
        Me.g1Insert.TabIndex = 31
        Me.g1Insert.Text = "Insert"
        '
        'DataGrid1
        '
        Me.DataGrid1.BackgroundColor = System.Drawing.SystemColors.Control
        Me.DataGrid1.CaptionBackColor = System.Drawing.SystemColors.Control
        Me.DataGrid1.DataMember = ""
        Me.DataGrid1.HeaderForeColor = System.Drawing.SystemColors.ControlText
        Me.DataGrid1.Location = New System.Drawing.Point(8, 8)
        Me.DataGrid1.Name = "DataGrid1"
        Me.DataGrid1.Size = New System.Drawing.Size(768, 104)
        Me.DataGrid1.TabIndex = 30
        '
        'g2Cancel
        '
        Me.g2Cancel.Location = New System.Drawing.Point(393, 264)
        Me.g2Cancel.Name = "g2Cancel"
        Me.g2Cancel.Size = New System.Drawing.Size(88, 24)
        Me.g2Cancel.TabIndex = 41
        Me.g2Cancel.Text = "Cancel"
        '
        'g2ok
        '
        Me.g2ok.Location = New System.Drawing.Point(297, 264)
        Me.g2ok.Name = "g2ok"
        Me.g2ok.Size = New System.Drawing.Size(88, 24)
        Me.g2ok.TabIndex = 40
        Me.g2ok.Text = "OK"
        '
        'g2Delete
        '
        Me.g2Delete.Location = New System.Drawing.Point(209, 264)
        Me.g2Delete.Name = "g2Delete"
        Me.g2Delete.Size = New System.Drawing.Size(88, 24)
        Me.g2Delete.TabIndex = 39
        Me.g2Delete.Text = "Delete"
        '
        'g2Edit
        '
        Me.g2Edit.Location = New System.Drawing.Point(105, 264)
        Me.g2Edit.Name = "g2Edit"
        Me.g2Edit.Size = New System.Drawing.Size(88, 24)
        Me.g2Edit.TabIndex = 38
        Me.g2Edit.Text = "Edit"
        '
        'g2Insert
        '
        Me.g2Insert.Location = New System.Drawing.Point(9, 264)
        Me.g2Insert.Name = "g2Insert"
        Me.g2Insert.Size = New System.Drawing.Size(88, 24)
        Me.g2Insert.TabIndex = 37
        Me.g2Insert.Text = "Insert"
        '
        'DataGrid2
        '
        Me.DataGrid2.BackgroundColor = System.Drawing.SystemColors.Control
        Me.DataGrid2.CaptionBackColor = System.Drawing.SystemColors.Control
        Me.DataGrid2.DataMember = ""
        Me.DataGrid2.HeaderForeColor = System.Drawing.SystemColors.ControlText
        Me.DataGrid2.Location = New System.Drawing.Point(8, 144)
        Me.DataGrid2.Name = "DataGrid2"
        Me.DataGrid2.Size = New System.Drawing.Size(768, 120)
        Me.DataGrid2.TabIndex = 36
        '
        'Text1
        '
        Me.Text1.Location = New System.Drawing.Point(72, 293)
        Me.Text1.Name = "Text1"
        Me.Text1.Size = New System.Drawing.Size(80, 20)
        Me.Text1.TabIndex = 42
        Me.Text1.Text = "Text1"
        '
        'Label1
        '
        Me.Label1.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label1.Location = New System.Drawing.Point(14, 293)
        Me.Label1.Name = "Label1"
        Me.Label1.Size = New System.Drawing.Size(56, 20)
        Me.Label1.TabIndex = 43
        Me.Label1.Text = "Obj #"
        Me.Label1.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label2
        '
        Me.Label2.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label2.Location = New System.Drawing.Point(14, 317)
        Me.Label2.Name = "Label2"
        Me.Label2.Size = New System.Drawing.Size(56, 20)
        Me.Label2.TabIndex = 44
        Me.Label2.Text = "Start"
        Me.Label2.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label3
        '
        Me.Label3.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label3.Location = New System.Drawing.Point(14, 341)
        Me.Label3.Name = "Label3"
        Me.Label3.Size = New System.Drawing.Size(82, 20)
        Me.Label3.TabIndex = 45
        Me.Label3.Text = "Responsible"
        Me.Label3.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label4
        '
        Me.Label4.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label4.Location = New System.Drawing.Point(14, 369)
        Me.Label4.Name = "Label4"
        Me.Label4.Size = New System.Drawing.Size(98, 20)
        Me.Label4.TabIndex = 46
        Me.Label4.Text = "Should be done"
        Me.Label4.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label5
        '
        Me.Label5.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label5.Location = New System.Drawing.Point(184, 293)
        Me.Label5.Name = "Label5"
        Me.Label5.Size = New System.Drawing.Size(40, 20)
        Me.Label5.TabIndex = 47
        Me.Label5.Text = "Title"
        Me.Label5.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Text2
        '
        Me.Text2.Location = New System.Drawing.Point(232, 293)
        Me.Text2.Name = "Text2"
        Me.Text2.Size = New System.Drawing.Size(448, 20)
        Me.Text2.TabIndex = 48
        Me.Text2.Text = "Text2"
        '
        'Label6
        '
        Me.Label6.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label6.Location = New System.Drawing.Point(176, 317)
        Me.Label6.Name = "Label6"
        Me.Label6.Size = New System.Drawing.Size(56, 20)
        Me.Label6.TabIndex = 49
        Me.Label6.Text = "Target"
        Me.Label6.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label7
        '
        Me.Label7.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label7.Location = New System.Drawing.Point(336, 317)
        Me.Label7.Name = "Label7"
        Me.Label7.Size = New System.Drawing.Size(72, 20)
        Me.Label7.TabIndex = 50
        Me.Label7.Text = "Completed"
        Me.Label7.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Start
        '
        Me.Start.Format = System.Windows.Forms.DateTimePickerFormat.[Short]
        Me.Start.Location = New System.Drawing.Point(72, 317)
        Me.Start.Name = "Start"
        Me.Start.Size = New System.Drawing.Size(96, 20)
        Me.Start.TabIndex = 51
        '
        'Target
        '
        Me.Target.Format = System.Windows.Forms.DateTimePickerFormat.[Short]
        Me.Target.Location = New System.Drawing.Point(232, 317)
        Me.Target.Name = "Target"
        Me.Target.Size = New System.Drawing.Size(96, 20)
        Me.Target.TabIndex = 52
        '
        'Completed
        '
        Me.Completed.Format = System.Windows.Forms.DateTimePickerFormat.[Short]
        Me.Completed.Location = New System.Drawing.Point(416, 317)
        Me.Completed.Name = "Completed"
        Me.Completed.Size = New System.Drawing.Size(96, 20)
        Me.Completed.TabIndex = 53
        '
        'Combo1
        '
        Me.Combo1.FormattingEnabled = True
        Me.Combo1.Location = New System.Drawing.Point(104, 341)
        Me.Combo1.Name = "Combo1"
        Me.Combo1.Size = New System.Drawing.Size(160, 21)
        Me.Combo1.TabIndex = 54
        Me.Combo1.Text = "Combo1"
        '
        'PickFly1
        '
        Me.PickFly1.FormattingEnabled = True
        Me.PickFly1.Location = New System.Drawing.Point(352, 341)
        Me.PickFly1.Name = "PickFly1"
        Me.PickFly1.Size = New System.Drawing.Size(160, 21)
        Me.PickFly1.TabIndex = 55
        Me.PickFly1.Text = "PickFly1"
        '
        'Label8
        '
        Me.Label8.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label8.Location = New System.Drawing.Point(280, 341)
        Me.Label8.Name = "Label8"
        Me.Label8.Size = New System.Drawing.Size(64, 20)
        Me.Label8.TabIndex = 56
        Me.Label8.Text = "Discipline"
        Me.Label8.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Combo2
        '
        Me.Combo2.FormattingEnabled = True
        Me.Combo2.Location = New System.Drawing.Point(120, 369)
        Me.Combo2.Name = "Combo2"
        Me.Combo2.Size = New System.Drawing.Size(160, 21)
        Me.Combo2.TabIndex = 57
        Me.Combo2.Text = "Combo2"
        '
        'Spinner1
        '
        Me.Spinner1.Location = New System.Drawing.Point(288, 369)
        Me.Spinner1.Name = "Spinner1"
        Me.Spinner1.Size = New System.Drawing.Size(64, 20)
        Me.Spinner1.TabIndex = 58
        '
        'Combo3
        '
        Me.Combo3.FormattingEnabled = True
        Me.Combo3.Location = New System.Drawing.Point(360, 369)
        Me.Combo3.Name = "Combo3"
        Me.Combo3.Size = New System.Drawing.Size(160, 21)
        Me.Combo3.TabIndex = 59
        Me.Combo3.Text = "Combo3"
        '
        'Label9
        '
        Me.Label9.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label9.Location = New System.Drawing.Point(14, 397)
        Me.Label9.Name = "Label9"
        Me.Label9.Size = New System.Drawing.Size(106, 20)
        Me.Label9.TabIndex = 60
        Me.Label9.Text = "PPS Assessment"
        Me.Label9.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Combo4
        '
        Me.Combo4.FormattingEnabled = True
        Me.Combo4.Location = New System.Drawing.Point(120, 397)
        Me.Combo4.Name = "Combo4"
        Me.Combo4.Size = New System.Drawing.Size(400, 21)
        Me.Combo4.TabIndex = 61
        Me.Combo4.Text = "Combo4"
        '
        'Command1
        '
        Me.Command1.Location = New System.Drawing.Point(560, 395)
        Me.Command1.Name = "Command1"
        Me.Command1.Size = New System.Drawing.Size(120, 24)
        Me.Command1.TabIndex = 62
        Me.Command1.Text = "Answers"
        '
        'Label10
        '
        Me.Label10.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label10.Location = New System.Drawing.Point(16, 422)
        Me.Label10.Name = "Label10"
        Me.Label10.Size = New System.Drawing.Size(98, 24)
        Me.Label10.TabIndex = 63
        Me.Label10.Text = "Instructions"
        Me.Label10.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label11
        '
        Me.Label11.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label11.Location = New System.Drawing.Point(384, 422)
        Me.Label11.Name = "Label11"
        Me.Label11.Size = New System.Drawing.Size(240, 24)
        Me.Label11.TabIndex = 64
        Me.Label11.Text = "Notes    (F7 to import last completed note)"
        Me.Label11.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Edit1
        '
        Me.Edit1.AcceptsReturn = True
        Me.Edit1.AcceptsTab = True
        Me.Edit1.Location = New System.Drawing.Point(16, 446)
        Me.Edit1.Multiline = True
        Me.Edit1.Name = "Edit1"
        Me.Edit1.Size = New System.Drawing.Size(360, 90)
        Me.Edit1.TabIndex = 65
        Me.Edit1.Text = "Edit1"
        '
        'Edit2
        '
        Me.Edit2.AcceptsReturn = True
        Me.Edit2.AcceptsTab = True
        Me.Edit2.Location = New System.Drawing.Point(384, 446)
        Me.Edit2.Multiline = True
        Me.Edit2.Name = "Edit2"
        Me.Edit2.Size = New System.Drawing.Size(360, 90)
        Me.Edit2.TabIndex = 66
        Me.Edit2.Text = "Edit2"
        '
        'Plans
        '
        Me.AutoScaleBaseSize = New System.Drawing.Size(5, 13)
        Me.ClientSize = New System.Drawing.Size(794, 568)
        Me.Controls.Add(Me.Edit2)
        Me.Controls.Add(Me.Edit1)
        Me.Controls.Add(Me.Label11)
        Me.Controls.Add(Me.Label10)
        Me.Controls.Add(Me.Command1)
        Me.Controls.Add(Me.Combo4)
        Me.Controls.Add(Me.Label9)
        Me.Controls.Add(Me.Combo3)
        Me.Controls.Add(Me.Spinner1)
        Me.Controls.Add(Me.Combo2)
        Me.Controls.Add(Me.Label8)
        Me.Controls.Add(Me.PickFly1)
        Me.Controls.Add(Me.Combo1)
        Me.Controls.Add(Me.Completed)
        Me.Controls.Add(Me.Target)
        Me.Controls.Add(Me.Start)
        Me.Controls.Add(Me.Label7)
        Me.Controls.Add(Me.Label6)
        Me.Controls.Add(Me.Text2)
        Me.Controls.Add(Me.Label5)
        Me.Controls.Add(Me.Label4)
        Me.Controls.Add(Me.Label3)
        Me.Controls.Add(Me.Label2)
        Me.Controls.Add(Me.Label1)
        Me.Controls.Add(Me.Text1)
        Me.Controls.Add(Me.g2Cancel)
        Me.Controls.Add(Me.g2ok)
        Me.Controls.Add(Me.g2Delete)
        Me.Controls.Add(Me.g2Edit)
        Me.Controls.Add(Me.g2Insert)
        Me.Controls.Add(Me.DataGrid2)
        Me.Controls.Add(Me.g1Cancel)
        Me.Controls.Add(Me.g1OK)
        Me.Controls.Add(Me.g1Delete)
        Me.Controls.Add(Me.g1Edit)
        Me.Controls.Add(Me.g1Insert)
        Me.Controls.Add(Me.DataGrid1)
        Me.Icon = CType(resources.GetObject("$this.Icon"), System.Drawing.Icon)
        Me.MinimumSize = New System.Drawing.Size(800, 600)
        Me.Name = "Plans"
        Me.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent
        Me.Text = "The Personal Planning System - Plans"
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
        Me.Controls.SetChildIndex(Me.DataGrid2, 0)
        Me.Controls.SetChildIndex(Me.g2Insert, 0)
        Me.Controls.SetChildIndex(Me.g2Edit, 0)
        Me.Controls.SetChildIndex(Me.g2Delete, 0)
        Me.Controls.SetChildIndex(Me.g2ok, 0)
        Me.Controls.SetChildIndex(Me.g2Cancel, 0)
        Me.Controls.SetChildIndex(Me.Text1, 0)
        Me.Controls.SetChildIndex(Me.Label1, 0)
        Me.Controls.SetChildIndex(Me.Label2, 0)
        Me.Controls.SetChildIndex(Me.Label3, 0)
        Me.Controls.SetChildIndex(Me.Label4, 0)
        Me.Controls.SetChildIndex(Me.Label5, 0)
        Me.Controls.SetChildIndex(Me.Text2, 0)
        Me.Controls.SetChildIndex(Me.Label6, 0)
        Me.Controls.SetChildIndex(Me.Label7, 0)
        Me.Controls.SetChildIndex(Me.Start, 0)
        Me.Controls.SetChildIndex(Me.Target, 0)
        Me.Controls.SetChildIndex(Me.Completed, 0)
        Me.Controls.SetChildIndex(Me.Combo1, 0)
        Me.Controls.SetChildIndex(Me.PickFly1, 0)
        Me.Controls.SetChildIndex(Me.Label8, 0)
        Me.Controls.SetChildIndex(Me.Combo2, 0)
        Me.Controls.SetChildIndex(Me.Spinner1, 0)
        Me.Controls.SetChildIndex(Me.Combo3, 0)
        Me.Controls.SetChildIndex(Me.Label9, 0)
        Me.Controls.SetChildIndex(Me.Combo4, 0)
        Me.Controls.SetChildIndex(Me.Command1, 0)
        Me.Controls.SetChildIndex(Me.Label10, 0)
        Me.Controls.SetChildIndex(Me.Label11, 0)
        Me.Controls.SetChildIndex(Me.Edit1, 0)
        Me.Controls.SetChildIndex(Me.Edit2, 0)
        CType(Me.DataGrid1, System.ComponentModel.ISupportInitialize).EndInit()
        CType(Me.DataGrid2, System.ComponentModel.ISupportInitialize).EndInit()
        CType(Me.Spinner1, System.ComponentModel.ISupportInitialize).EndInit()
        Me.ResumeLayout(False)
        Me.PerformLayout()

    End Sub


End Class
