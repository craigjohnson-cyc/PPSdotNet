<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class Goals
    Inherits PPSmain.gForm

#Region " Windows Form Designer generated code "

    Public Sub New()
        MyBase.New()

        'This call is required by the Windows Form Designer.
        InitializeComponent()

        'Add any initialization after the InitializeComponent() call
        'cusBehaviorGoals = New cusBehaviorGoals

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
    Friend WithEvents DataGrid1 As System.Windows.Forms.DataGrid
    Friend WithEvents Edit1 As System.Windows.Forms.TextBox
    Friend WithEvents Edit2 As System.Windows.Forms.TextBox
    Friend WithEvents Edit3 As System.Windows.Forms.TextBox
    Friend WithEvents DataGrid2 As System.Windows.Forms.DataGrid
    'Friend WithEvents FormCancel As System.Windows.Forms.Button
    'Friend WithEvents FormOK As System.Windows.Forms.Button
    'Friend WithEvents FormApply As System.Windows.Forms.Button
    Friend WithEvents Label1 As System.Windows.Forms.Label
    Friend WithEvents Label2 As System.Windows.Forms.Label
    Friend WithEvents Label3 As System.Windows.Forms.Label
    Friend WithEvents g1Insert As System.Windows.Forms.Button
    Friend WithEvents g1Edit As System.Windows.Forms.Button
    Friend WithEvents g1Delete As System.Windows.Forms.Button
    Friend WithEvents g2Insert As System.Windows.Forms.Button
    Friend WithEvents g2Edit As System.Windows.Forms.Button
    Friend WithEvents g2Delete As System.Windows.Forms.Button
    Friend WithEvents g2Options As System.Windows.Forms.Button
    Friend WithEvents g1Ok As System.Windows.Forms.Button
    Friend WithEvents g1Cancel As System.Windows.Forms.Button
    Friend WithEvents g2OK As System.Windows.Forms.Button
    Friend WithEvents g2Cancel As System.Windows.Forms.Button
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()
        Dim resources As System.ComponentModel.ComponentResourceManager = New System.ComponentModel.ComponentResourceManager(GetType(Goals))
        Me.DataGrid1 = New System.Windows.Forms.DataGrid
        Me.Edit1 = New System.Windows.Forms.TextBox
        Me.Edit2 = New System.Windows.Forms.TextBox
        Me.Edit3 = New System.Windows.Forms.TextBox
        Me.DataGrid2 = New System.Windows.Forms.DataGrid
        Me.Label1 = New System.Windows.Forms.Label
        Me.Label2 = New System.Windows.Forms.Label
        Me.Label3 = New System.Windows.Forms.Label
        Me.g1Insert = New System.Windows.Forms.Button
        Me.g1Edit = New System.Windows.Forms.Button
        Me.g1Delete = New System.Windows.Forms.Button
        Me.g2Insert = New System.Windows.Forms.Button
        Me.g2Edit = New System.Windows.Forms.Button
        Me.g2Delete = New System.Windows.Forms.Button
        Me.g2Options = New System.Windows.Forms.Button
        Me.g1Ok = New System.Windows.Forms.Button
        Me.g1Cancel = New System.Windows.Forms.Button
        Me.g2OK = New System.Windows.Forms.Button
        Me.g2Cancel = New System.Windows.Forms.Button
        CType(Me.DataGrid1, System.ComponentModel.ISupportInitialize).BeginInit()
        CType(Me.DataGrid2, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.SuspendLayout()
        '
        'DataGrid1
        '
        Me.DataGrid1.BackgroundColor = System.Drawing.SystemColors.Control
        Me.DataGrid1.DataMember = ""
        Me.DataGrid1.HeaderForeColor = System.Drawing.SystemColors.ControlText
        Me.DataGrid1.Location = New System.Drawing.Point(8, 14)
        Me.DataGrid1.Name = "DataGrid1"
        Me.DataGrid1.Size = New System.Drawing.Size(776, 100)
        Me.DataGrid1.TabIndex = 0
        '
        'Edit1
        '
        Me.Edit1.AcceptsReturn = True
        Me.Edit1.AcceptsTab = True
        Me.Edit1.Location = New System.Drawing.Point(8, 181)
        Me.Edit1.Multiline = True
        Me.Edit1.Name = "Edit1"
        Me.Edit1.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.Edit1.Size = New System.Drawing.Size(368, 88)
        Me.Edit1.TabIndex = 1
        Me.Edit1.Text = "Edit1"
        '
        'Edit2
        '
        Me.Edit2.AcceptsReturn = True
        Me.Edit2.AcceptsTab = True
        Me.Edit2.Location = New System.Drawing.Point(416, 181)
        Me.Edit2.Multiline = True
        Me.Edit2.Name = "Edit2"
        Me.Edit2.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.Edit2.Size = New System.Drawing.Size(368, 88)
        Me.Edit2.TabIndex = 2
        Me.Edit2.Text = "Edit2"
        '
        'Edit3
        '
        Me.Edit3.AcceptsReturn = True
        Me.Edit3.AcceptsTab = True
        Me.Edit3.Location = New System.Drawing.Point(8, 309)
        Me.Edit3.Multiline = True
        Me.Edit3.Name = "Edit3"
        Me.Edit3.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.Edit3.Size = New System.Drawing.Size(776, 88)
        Me.Edit3.TabIndex = 3
        Me.Edit3.Text = "Edit3"
        '
        'DataGrid2
        '
        Me.DataGrid2.BackgroundColor = System.Drawing.SystemColors.Control
        Me.DataGrid2.DataMember = ""
        Me.DataGrid2.HeaderForeColor = System.Drawing.SystemColors.ControlText
        Me.DataGrid2.Location = New System.Drawing.Point(8, 404)
        Me.DataGrid2.Name = "DataGrid2"
        Me.DataGrid2.Size = New System.Drawing.Size(776, 100)
        Me.DataGrid2.TabIndex = 4
        '
        'Label1
        '
        Me.Label1.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label1.Location = New System.Drawing.Point(8, 149)
        Me.Label1.Name = "Label1"
        Me.Label1.Size = New System.Drawing.Size(368, 24)
        Me.Label1.TabIndex = 19
        Me.Label1.Text = "Goal as stated by people close to"
        Me.Label1.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label2
        '
        Me.Label2.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label2.Location = New System.Drawing.Point(416, 149)
        Me.Label2.Name = "Label2"
        Me.Label2.Size = New System.Drawing.Size(368, 24)
        Me.Label2.TabIndex = 20
        Me.Label2.Text = "Goal as stated by people close to"
        Me.Label2.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label3
        '
        Me.Label3.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label3.Location = New System.Drawing.Point(8, 277)
        Me.Label3.Name = "Label3"
        Me.Label3.Size = New System.Drawing.Size(368, 24)
        Me.Label3.TabIndex = 21
        Me.Label3.Text = "Notes"
        Me.Label3.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'g1Insert
        '
        Me.g1Insert.Location = New System.Drawing.Point(8, 114)
        Me.g1Insert.Name = "g1Insert"
        Me.g1Insert.Size = New System.Drawing.Size(88, 24)
        Me.g1Insert.TabIndex = 22
        Me.g1Insert.Text = "Insert"
        '
        'g1Edit
        '
        Me.g1Edit.Location = New System.Drawing.Point(104, 114)
        Me.g1Edit.Name = "g1Edit"
        Me.g1Edit.Size = New System.Drawing.Size(88, 24)
        Me.g1Edit.TabIndex = 23
        Me.g1Edit.Text = "Edit"
        '
        'g1Delete
        '
        Me.g1Delete.Location = New System.Drawing.Point(208, 114)
        Me.g1Delete.Name = "g1Delete"
        Me.g1Delete.Size = New System.Drawing.Size(88, 24)
        Me.g1Delete.TabIndex = 24
        Me.g1Delete.Text = "Delete"
        '
        'g2Insert
        '
        Me.g2Insert.Location = New System.Drawing.Point(8, 504)
        Me.g2Insert.Name = "g2Insert"
        Me.g2Insert.Size = New System.Drawing.Size(88, 24)
        Me.g2Insert.TabIndex = 25
        Me.g2Insert.Text = "Insert"
        '
        'g2Edit
        '
        Me.g2Edit.Location = New System.Drawing.Point(104, 504)
        Me.g2Edit.Name = "g2Edit"
        Me.g2Edit.Size = New System.Drawing.Size(88, 24)
        Me.g2Edit.TabIndex = 26
        Me.g2Edit.Text = "Edit"
        '
        'g2Delete
        '
        Me.g2Delete.Location = New System.Drawing.Point(200, 504)
        Me.g2Delete.Name = "g2Delete"
        Me.g2Delete.Size = New System.Drawing.Size(88, 24)
        Me.g2Delete.TabIndex = 27
        Me.g2Delete.Text = "Delete"
        '
        'g2Options
        '
        Me.g2Options.Location = New System.Drawing.Point(296, 504)
        Me.g2Options.Name = "g2Options"
        Me.g2Options.Size = New System.Drawing.Size(88, 24)
        Me.g2Options.TabIndex = 28
        Me.g2Options.Text = "Go To"
        '
        'g1Ok
        '
        Me.g1Ok.Location = New System.Drawing.Point(304, 114)
        Me.g1Ok.Name = "g1Ok"
        Me.g1Ok.Size = New System.Drawing.Size(88, 24)
        Me.g1Ok.TabIndex = 31
        Me.g1Ok.Text = "OK"
        '
        'g1Cancel
        '
        Me.g1Cancel.Location = New System.Drawing.Point(432, 114)
        Me.g1Cancel.Name = "g1Cancel"
        Me.g1Cancel.Size = New System.Drawing.Size(88, 24)
        Me.g1Cancel.TabIndex = 32
        Me.g1Cancel.Text = "Cancel"
        '
        'g2OK
        '
        Me.g2OK.Location = New System.Drawing.Point(384, 504)
        Me.g2OK.Name = "g2OK"
        Me.g2OK.Size = New System.Drawing.Size(88, 24)
        Me.g2OK.TabIndex = 33
        Me.g2OK.Text = "OK"
        '
        'g2Cancel
        '
        Me.g2Cancel.Location = New System.Drawing.Point(472, 504)
        Me.g2Cancel.Name = "g2Cancel"
        Me.g2Cancel.Size = New System.Drawing.Size(88, 24)
        Me.g2Cancel.TabIndex = 34
        Me.g2Cancel.Text = "Cancel"
        '
        'Goals
        '
        Me.AutoScaleBaseSize = New System.Drawing.Size(5, 13)
        Me.ClientSize = New System.Drawing.Size(792, 566)
        Me.Controls.Add(Me.g2Cancel)
        Me.Controls.Add(Me.g2OK)
        Me.Controls.Add(Me.g1Cancel)
        Me.Controls.Add(Me.g1Ok)
        Me.Controls.Add(Me.g2Options)
        Me.Controls.Add(Me.g2Delete)
        Me.Controls.Add(Me.g2Edit)
        Me.Controls.Add(Me.g2Insert)
        Me.Controls.Add(Me.g1Delete)
        Me.Controls.Add(Me.g1Edit)
        Me.Controls.Add(Me.g1Insert)
        Me.Controls.Add(Me.Label3)
        Me.Controls.Add(Me.Label2)
        Me.Controls.Add(Me.Label1)
        Me.Controls.Add(Me.Edit3)
        Me.Controls.Add(Me.Edit2)
        Me.Controls.Add(Me.Edit1)
        Me.Controls.Add(Me.DataGrid2)
        Me.Controls.Add(Me.DataGrid1)
        Me.Icon = CType(resources.GetObject("$this.Icon"), System.Drawing.Icon)
        Me.Name = "Goals"
        Me.Text = "Personal Goals"
        Me.Controls.SetChildIndex(Me.DataGrid1, 0)
        Me.Controls.SetChildIndex(Me.DataGrid2, 0)
        Me.Controls.SetChildIndex(Me.Edit1, 0)
        Me.Controls.SetChildIndex(Me.Edit2, 0)
        Me.Controls.SetChildIndex(Me.Edit3, 0)
        Me.Controls.SetChildIndex(Me.Label1, 0)
        Me.Controls.SetChildIndex(Me.Label2, 0)
        Me.Controls.SetChildIndex(Me.Label3, 0)
        Me.Controls.SetChildIndex(Me.g1Insert, 0)
        Me.Controls.SetChildIndex(Me.g1Edit, 0)
        Me.Controls.SetChildIndex(Me.g1Delete, 0)
        Me.Controls.SetChildIndex(Me.g2Insert, 0)
        Me.Controls.SetChildIndex(Me.g2Edit, 0)
        Me.Controls.SetChildIndex(Me.g2Delete, 0)
        Me.Controls.SetChildIndex(Me.g2Options, 0)
        Me.Controls.SetChildIndex(Me.btnOK, 0)
        Me.Controls.SetChildIndex(Me.btnCancel, 0)
        Me.Controls.SetChildIndex(Me.btnApply, 0)
        Me.Controls.SetChildIndex(Me.btnSpellChkr, 0)
        Me.Controls.SetChildIndex(Me.g1Ok, 0)
        Me.Controls.SetChildIndex(Me.g1Cancel, 0)
        Me.Controls.SetChildIndex(Me.g2OK, 0)
        Me.Controls.SetChildIndex(Me.g2Cancel, 0)
        CType(Me.DataGrid1, System.ComponentModel.ISupportInitialize).EndInit()
        CType(Me.DataGrid2, System.ComponentModel.ISupportInitialize).EndInit()
        Me.ResumeLayout(False)

    End Sub

#End Region

End Class
