<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class MasterPlanFolder
    Inherits PPSmain.gForm


    Public Sub New()
        MyBase.New()

        'This call is required by the Windows Form Designer.
        InitializeComponent()

        'Add any initialization after the InitializeComponent() call
        ' cusBehaviorMasterPlanFolder = New cusBehaviorMasterPlanFolder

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
    Friend WithEvents g2Cancel As System.Windows.Forms.Button
    Friend WithEvents g2OK As System.Windows.Forms.Button
    Friend WithEvents g2Delete As System.Windows.Forms.Button
    Friend WithEvents g2Edit As System.Windows.Forms.Button
    Friend WithEvents g2Insert As System.Windows.Forms.Button
    Friend WithEvents DataGrid2 As System.Windows.Forms.DataGrid
    Friend WithEvents Label1 As System.Windows.Forms.Label
    Friend WithEvents Label2 As System.Windows.Forms.Label
    Friend WithEvents Label3 As System.Windows.Forms.Label
    Friend WithEvents Label4 As System.Windows.Forms.Label
    Friend WithEvents Label5 As System.Windows.Forms.Label
    Friend WithEvents Label6 As System.Windows.Forms.Label
    Friend WithEvents Label7 As System.Windows.Forms.Label
    Friend WithEvents Label8 As System.Windows.Forms.Label
    Friend WithEvents Label9 As System.Windows.Forms.Label
    Friend WithEvents Text1 As HTextBox
    Friend WithEvents Text2 As HTextBox
    Friend WithEvents Text3 As HTextBox
    Friend WithEvents Combo1 As System.Windows.Forms.ComboBox
    Friend WithEvents Combo2 As System.Windows.Forms.ComboBox
    Friend WithEvents NumericUpDown1 As System.Windows.Forms.NumericUpDown
    Friend WithEvents Combo3 As System.Windows.Forms.ComboBox
    Friend WithEvents Pickfly1 As System.Windows.Forms.ComboBox
    Friend WithEvents Combo4 As System.Windows.Forms.ComboBox
    Friend WithEvents edit1 As HTextBox
    Friend WithEvents edit2 As HTextBox
    'Required by the Windows Form Designer
    Private components As System.ComponentModel.IContainer

    'NOTE: The following procedure is required by the Windows Form Designer
    'It can be modified using the Windows Form Designer.  
    'Do not modify it using the code editor.
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()
        Dim resources As System.ComponentModel.ComponentResourceManager = New System.ComponentModel.ComponentResourceManager(GetType(MasterPlanFolder))
        Me.g1Cancel = New System.Windows.Forms.Button
        Me.g1OK = New System.Windows.Forms.Button
        Me.g1Delete = New System.Windows.Forms.Button
        Me.g1Edit = New System.Windows.Forms.Button
        Me.g1Insert = New System.Windows.Forms.Button
        Me.DataGrid1 = New System.Windows.Forms.DataGrid
        Me.g2Cancel = New System.Windows.Forms.Button
        Me.g2OK = New System.Windows.Forms.Button
        Me.g2Delete = New System.Windows.Forms.Button
        Me.g2Edit = New System.Windows.Forms.Button
        Me.g2Insert = New System.Windows.Forms.Button
        Me.DataGrid2 = New System.Windows.Forms.DataGrid
        Me.Label1 = New System.Windows.Forms.Label
        Me.Label2 = New System.Windows.Forms.Label
        Me.Label3 = New System.Windows.Forms.Label
        Me.Label4 = New System.Windows.Forms.Label
        Me.Label5 = New System.Windows.Forms.Label
        Me.Label6 = New System.Windows.Forms.Label
        Me.Label7 = New System.Windows.Forms.Label
        Me.Label8 = New System.Windows.Forms.Label
        Me.Label9 = New System.Windows.Forms.Label
        Me.Text1 = New PPSmain.HTextBox
        Me.Text2 = New PPSmain.HTextBox
        Me.Text3 = New PPSmain.HTextBox
        Me.Combo1 = New System.Windows.Forms.ComboBox
        Me.Combo2 = New System.Windows.Forms.ComboBox
        Me.NumericUpDown1 = New System.Windows.Forms.NumericUpDown
        Me.Combo3 = New System.Windows.Forms.ComboBox
        Me.Pickfly1 = New System.Windows.Forms.ComboBox
        Me.Combo4 = New System.Windows.Forms.ComboBox
        Me.edit1 = New PPSmain.HTextBox
        Me.edit2 = New PPSmain.HTextBox
        CType(Me.DataGrid1, System.ComponentModel.ISupportInitialize).BeginInit()
        CType(Me.DataGrid2, System.ComponentModel.ISupportInitialize).BeginInit()
        CType(Me.NumericUpDown1, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.SuspendLayout()
        '
        'g1Cancel
        '
        Me.g1Cancel.Location = New System.Drawing.Point(404, 146)
        Me.g1Cancel.Name = "g1Cancel"
        Me.g1Cancel.Size = New System.Drawing.Size(88, 24)
        Me.g1Cancel.TabIndex = 42
        Me.g1Cancel.Text = "Cancel"
        '
        'g1OK
        '
        Me.g1OK.Location = New System.Drawing.Point(308, 146)
        Me.g1OK.Name = "g1OK"
        Me.g1OK.Size = New System.Drawing.Size(88, 24)
        Me.g1OK.TabIndex = 41
        Me.g1OK.Text = "OK"
        '
        'g1Delete
        '
        Me.g1Delete.Location = New System.Drawing.Point(212, 146)
        Me.g1Delete.Name = "g1Delete"
        Me.g1Delete.Size = New System.Drawing.Size(88, 24)
        Me.g1Delete.TabIndex = 40
        Me.g1Delete.Text = "Delete"
        '
        'g1Edit
        '
        Me.g1Edit.Location = New System.Drawing.Point(108, 146)
        Me.g1Edit.Name = "g1Edit"
        Me.g1Edit.Size = New System.Drawing.Size(88, 24)
        Me.g1Edit.TabIndex = 39
        Me.g1Edit.Text = "Edit"
        '
        'g1Insert
        '
        Me.g1Insert.Location = New System.Drawing.Point(12, 146)
        Me.g1Insert.Name = "g1Insert"
        Me.g1Insert.Size = New System.Drawing.Size(88, 24)
        Me.g1Insert.TabIndex = 38
        Me.g1Insert.Text = "Insert"
        '
        'DataGrid1
        '
        Me.DataGrid1.AllowSorting = False
        Me.DataGrid1.BackgroundColor = System.Drawing.SystemColors.Control
        Me.DataGrid1.DataMember = ""
        Me.DataGrid1.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.DataGrid1.HeaderForeColor = System.Drawing.SystemColors.ControlText
        Me.DataGrid1.Location = New System.Drawing.Point(12, 3)
        Me.DataGrid1.Name = "DataGrid1"
        Me.DataGrid1.Size = New System.Drawing.Size(768, 142)
        Me.DataGrid1.TabIndex = 37
        '
        'g2Cancel
        '
        Me.g2Cancel.Location = New System.Drawing.Point(404, 304)
        Me.g2Cancel.Name = "g2Cancel"
        Me.g2Cancel.Size = New System.Drawing.Size(88, 24)
        Me.g2Cancel.TabIndex = 48
        Me.g2Cancel.Text = "Cancel"
        '
        'g2OK
        '
        Me.g2OK.Location = New System.Drawing.Point(308, 304)
        Me.g2OK.Name = "g2OK"
        Me.g2OK.Size = New System.Drawing.Size(88, 24)
        Me.g2OK.TabIndex = 47
        Me.g2OK.Text = "OK"
        '
        'g2Delete
        '
        Me.g2Delete.Location = New System.Drawing.Point(212, 304)
        Me.g2Delete.Name = "g2Delete"
        Me.g2Delete.Size = New System.Drawing.Size(88, 24)
        Me.g2Delete.TabIndex = 46
        Me.g2Delete.Text = "Delete"
        '
        'g2Edit
        '
        Me.g2Edit.Location = New System.Drawing.Point(108, 304)
        Me.g2Edit.Name = "g2Edit"
        Me.g2Edit.Size = New System.Drawing.Size(88, 24)
        Me.g2Edit.TabIndex = 45
        Me.g2Edit.Text = "Edit"
        '
        'g2Insert
        '
        Me.g2Insert.Location = New System.Drawing.Point(12, 304)
        Me.g2Insert.Name = "g2Insert"
        Me.g2Insert.Size = New System.Drawing.Size(88, 24)
        Me.g2Insert.TabIndex = 44
        Me.g2Insert.Text = "Insert"
        '
        'DataGrid2
        '
        Me.DataGrid2.AllowSorting = False
        Me.DataGrid2.BackgroundColor = System.Drawing.SystemColors.Control
        Me.DataGrid2.DataMember = ""
        Me.DataGrid2.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.DataGrid2.HeaderForeColor = System.Drawing.SystemColors.ControlText
        Me.DataGrid2.Location = New System.Drawing.Point(12, 173)
        Me.DataGrid2.Name = "DataGrid2"
        Me.DataGrid2.Size = New System.Drawing.Size(768, 131)
        Me.DataGrid2.TabIndex = 43
        '
        'Label1
        '
        Me.Label1.AutoSize = True
        Me.Label1.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label1.Location = New System.Drawing.Point(17, 337)
        Me.Label1.Name = "Label1"
        Me.Label1.Size = New System.Drawing.Size(33, 13)
        Me.Label1.TabIndex = 49
        Me.Label1.Text = "Obj #"
        Me.Label1.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label2
        '
        Me.Label2.AutoSize = True
        Me.Label2.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label2.Location = New System.Drawing.Point(17, 362)
        Me.Label2.Name = "Label2"
        Me.Label2.Size = New System.Drawing.Size(90, 13)
        Me.Label2.TabIndex = 50
        Me.Label2.Text = "Days to Complete"
        Me.Label2.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label3
        '
        Me.Label3.AutoSize = True
        Me.Label3.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label3.Location = New System.Drawing.Point(17, 388)
        Me.Label3.Name = "Label3"
        Me.Label3.Size = New System.Drawing.Size(82, 13)
        Me.Label3.TabIndex = 51
        Me.Label3.Text = "Should be done"
        Me.Label3.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label4
        '
        Me.Label4.AutoSize = True
        Me.Label4.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label4.Location = New System.Drawing.Point(17, 413)
        Me.Label4.Name = "Label4"
        Me.Label4.Size = New System.Drawing.Size(87, 13)
        Me.Label4.TabIndex = 52
        Me.Label4.Text = "PPS Assessment"
        Me.Label4.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label5
        '
        Me.Label5.AutoSize = True
        Me.Label5.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label5.Location = New System.Drawing.Point(17, 431)
        Me.Label5.Name = "Label5"
        Me.Label5.Size = New System.Drawing.Size(61, 13)
        Me.Label5.TabIndex = 53
        Me.Label5.Text = "Instructions"
        Me.Label5.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label6
        '
        Me.Label6.AutoSize = True
        Me.Label6.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label6.Location = New System.Drawing.Point(182, 337)
        Me.Label6.Name = "Label6"
        Me.Label6.Size = New System.Drawing.Size(27, 13)
        Me.Label6.TabIndex = 54
        Me.Label6.Text = "Title"
        Me.Label6.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label7
        '
        Me.Label7.AutoSize = True
        Me.Label7.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label7.Location = New System.Drawing.Point(314, 362)
        Me.Label7.Name = "Label7"
        Me.Label7.Size = New System.Drawing.Size(101, 13)
        Me.Label7.TabIndex = 55
        Me.Label7.Text = "Responsible Person"
        Me.Label7.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label8
        '
        Me.Label8.AutoSize = True
        Me.Label8.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label8.Location = New System.Drawing.Point(367, 388)
        Me.Label8.Name = "Label8"
        Me.Label8.Size = New System.Drawing.Size(52, 13)
        Me.Label8.TabIndex = 56
        Me.Label8.Text = "Discipline"
        Me.Label8.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label9
        '
        Me.Label9.AutoSize = True
        Me.Label9.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label9.Location = New System.Drawing.Point(401, 431)
        Me.Label9.Name = "Label9"
        Me.Label9.Size = New System.Drawing.Size(35, 13)
        Me.Label9.TabIndex = 57
        Me.Label9.Text = "Notes"
        Me.Label9.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Text1
        '
        Me.Text1.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Text1.Location = New System.Drawing.Point(58, 333)
        Me.Text1.MaxLength = 6
        Me.Text1.Name = "Text1"
        Me.Text1.Size = New System.Drawing.Size(114, 20)
        Me.Text1.TabIndex = 58
        '
        'Text2
        '
        Me.Text2.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Text2.Location = New System.Drawing.Point(211, 333)
        Me.Text2.MaxLength = 35
        Me.Text2.Name = "Text2"
        Me.Text2.Size = New System.Drawing.Size(394, 20)
        Me.Text2.TabIndex = 59
        '
        'Text3
        '
        Me.Text3.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Text3.Location = New System.Drawing.Point(109, 358)
        Me.Text3.MaxLength = 6
        Me.Text3.Name = "Text3"
        Me.Text3.Size = New System.Drawing.Size(63, 20)
        Me.Text3.TabIndex = 60
        '
        'Combo1
        '
        Me.Combo1.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Combo1.FormattingEnabled = True
        Me.Combo1.Location = New System.Drawing.Point(421, 358)
        Me.Combo1.Name = "Combo1"
        Me.Combo1.Size = New System.Drawing.Size(273, 21)
        Me.Combo1.TabIndex = 61
        '
        'Combo2
        '
        Me.Combo2.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Combo2.FormattingEnabled = True
        Me.Combo2.Location = New System.Drawing.Point(101, 384)
        Me.Combo2.Name = "Combo2"
        Me.Combo2.Size = New System.Drawing.Size(95, 21)
        Me.Combo2.TabIndex = 62
        '
        'NumericUpDown1
        '
        Me.NumericUpDown1.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.NumericUpDown1.Location = New System.Drawing.Point(202, 384)
        Me.NumericUpDown1.Name = "NumericUpDown1"
        Me.NumericUpDown1.Size = New System.Drawing.Size(47, 20)
        Me.NumericUpDown1.TabIndex = 63
        '
        'Combo3
        '
        Me.Combo3.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Combo3.FormattingEnabled = True
        Me.Combo3.Location = New System.Drawing.Point(255, 384)
        Me.Combo3.Name = "Combo3"
        Me.Combo3.Size = New System.Drawing.Size(95, 21)
        Me.Combo3.TabIndex = 64
        '
        'Pickfly1
        '
        Me.Pickfly1.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Pickfly1.FormattingEnabled = True
        Me.Pickfly1.Location = New System.Drawing.Point(421, 384)
        Me.Pickfly1.Name = "Pickfly1"
        Me.Pickfly1.Size = New System.Drawing.Size(273, 21)
        Me.Pickfly1.TabIndex = 65
        '
        'Combo4
        '
        Me.Combo4.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Combo4.FormattingEnabled = True
        Me.Combo4.Location = New System.Drawing.Point(110, 409)
        Me.Combo4.Name = "Combo4"
        Me.Combo4.Size = New System.Drawing.Size(275, 21)
        Me.Combo4.TabIndex = 66
        '
        'edit1
        '
        Me.edit1.AcceptsReturn = True
        Me.edit1.AcceptsTab = True
        Me.edit1.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.edit1.Location = New System.Drawing.Point(18, 447)
        Me.edit1.Multiline = True
        Me.edit1.Name = "edit1"
        Me.edit1.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.edit1.Size = New System.Drawing.Size(364, 88)
        Me.edit1.TabIndex = 67
        '
        'edit2
        '
        Me.edit2.AcceptsReturn = True
        Me.edit2.AcceptsTab = True
        Me.edit2.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.edit2.Location = New System.Drawing.Point(402, 447)
        Me.edit2.Multiline = True
        Me.edit2.Name = "edit2"
        Me.edit2.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.edit2.Size = New System.Drawing.Size(364, 88)
        Me.edit2.TabIndex = 68
        '
        'MasterPlanFolder
        '
        Me.AutoScaleBaseSize = New System.Drawing.Size(5, 13)
        Me.ClientSize = New System.Drawing.Size(792, 566)
        Me.Controls.Add(Me.edit2)
        Me.Controls.Add(Me.edit1)
        Me.Controls.Add(Me.Combo4)
        Me.Controls.Add(Me.Pickfly1)
        Me.Controls.Add(Me.Combo3)
        Me.Controls.Add(Me.NumericUpDown1)
        Me.Controls.Add(Me.Combo2)
        Me.Controls.Add(Me.Combo1)
        Me.Controls.Add(Me.Text3)
        Me.Controls.Add(Me.Text2)
        Me.Controls.Add(Me.Text1)
        Me.Controls.Add(Me.Label9)
        Me.Controls.Add(Me.Label8)
        Me.Controls.Add(Me.Label7)
        Me.Controls.Add(Me.Label6)
        Me.Controls.Add(Me.Label5)
        Me.Controls.Add(Me.Label4)
        Me.Controls.Add(Me.Label3)
        Me.Controls.Add(Me.Label2)
        Me.Controls.Add(Me.Label1)
        Me.Controls.Add(Me.g2Cancel)
        Me.Controls.Add(Me.g2OK)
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
        Me.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Icon = CType(resources.GetObject("$this.Icon"), System.Drawing.Icon)
        Me.Name = "MasterPlanFolder"
        Me.Text = "Master Plan Folders"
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
        Me.Controls.SetChildIndex(Me.g2OK, 0)
        Me.Controls.SetChildIndex(Me.g2Cancel, 0)
        Me.Controls.SetChildIndex(Me.Label1, 0)
        Me.Controls.SetChildIndex(Me.Label2, 0)
        Me.Controls.SetChildIndex(Me.Label3, 0)
        Me.Controls.SetChildIndex(Me.Label4, 0)
        Me.Controls.SetChildIndex(Me.Label5, 0)
        Me.Controls.SetChildIndex(Me.Label6, 0)
        Me.Controls.SetChildIndex(Me.Label7, 0)
        Me.Controls.SetChildIndex(Me.Label8, 0)
        Me.Controls.SetChildIndex(Me.Label9, 0)
        Me.Controls.SetChildIndex(Me.Text1, 0)
        Me.Controls.SetChildIndex(Me.Text2, 0)
        Me.Controls.SetChildIndex(Me.Text3, 0)
        Me.Controls.SetChildIndex(Me.Combo1, 0)
        Me.Controls.SetChildIndex(Me.Combo2, 0)
        Me.Controls.SetChildIndex(Me.NumericUpDown1, 0)
        Me.Controls.SetChildIndex(Me.Combo3, 0)
        Me.Controls.SetChildIndex(Me.Pickfly1, 0)
        Me.Controls.SetChildIndex(Me.Combo4, 0)
        Me.Controls.SetChildIndex(Me.edit1, 0)
        Me.Controls.SetChildIndex(Me.edit2, 0)
        CType(Me.DataGrid1, System.ComponentModel.ISupportInitialize).EndInit()
        CType(Me.DataGrid2, System.ComponentModel.ISupportInitialize).EndInit()
        CType(Me.NumericUpDown1, System.ComponentModel.ISupportInitialize).EndInit()
        Me.ResumeLayout(False)
        Me.PerformLayout()

    End Sub


End Class
