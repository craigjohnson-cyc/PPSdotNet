<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class PickLister
    Inherits PPSmain.gForm


    Public Sub New()
        MyBase.New()

        'This call is required by the Windows Form Designer.
        InitializeComponent()

        'Add any initialization after the InitializeComponent() call
        'cusBehaviorPickLister = New cusBehaviorPickLister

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
    Friend WithEvents DataGrid1 As System.Windows.Forms.DataGrid
    Friend WithEvents DataGrid2 As System.Windows.Forms.DataGrid
    Friend WithEvents g2Insert As System.Windows.Forms.Button
    Friend WithEvents g2Edit As System.Windows.Forms.Button
    Friend WithEvents g2Delete As System.Windows.Forms.Button
    Friend WithEvents g2OK As System.Windows.Forms.Button
    Friend WithEvents g2Cancel As System.Windows.Forms.Button
    Friend WithEvents g2Options As System.Windows.Forms.Button

    'Required by the Windows Form Designer
    Private components As System.ComponentModel.IContainer

    'NOTE: The following procedure is required by the Windows Form Designer
    'It can be modified using the Windows Form Designer.  
    'Do not modify it using the code editor.
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()
        Dim resources As System.ComponentModel.ComponentResourceManager = New System.ComponentModel.ComponentResourceManager(GetType(PickLister))
        Me.DataGrid1 = New System.Windows.Forms.DataGrid
        Me.DataGrid2 = New System.Windows.Forms.DataGrid
        Me.g2Insert = New System.Windows.Forms.Button
        Me.g2Edit = New System.Windows.Forms.Button
        Me.g2Delete = New System.Windows.Forms.Button
        Me.g2OK = New System.Windows.Forms.Button
        Me.g2Cancel = New System.Windows.Forms.Button
        Me.g2Options = New System.Windows.Forms.Button
        CType(Me.DataGrid1, System.ComponentModel.ISupportInitialize).BeginInit()
        CType(Me.DataGrid2, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.SuspendLayout()
        '
        'DataGrid1
        '
        Me.DataGrid1.BackgroundColor = System.Drawing.SystemColors.Control
        Me.DataGrid1.DataMember = ""
        Me.DataGrid1.HeaderForeColor = System.Drawing.SystemColors.ControlText
        Me.DataGrid1.Location = New System.Drawing.Point(12, 12)
        Me.DataGrid1.Name = "DataGrid1"
        Me.DataGrid1.Size = New System.Drawing.Size(380, 500)
        Me.DataGrid1.TabIndex = 7
        '
        'DataGrid2
        '
        Me.DataGrid2.BackgroundColor = System.Drawing.SystemColors.Control
        Me.DataGrid2.DataMember = ""
        Me.DataGrid2.HeaderForeColor = System.Drawing.SystemColors.ControlText
        Me.DataGrid2.Location = New System.Drawing.Point(401, 12)
        Me.DataGrid2.Name = "DataGrid2"
        Me.DataGrid2.Size = New System.Drawing.Size(380, 477)
        Me.DataGrid2.TabIndex = 8
        '
        'g2Insert
        '
        Me.g2Insert.Location = New System.Drawing.Point(401, 488)
        Me.g2Insert.Name = "g2Insert"
        Me.g2Insert.Size = New System.Drawing.Size(57, 24)
        Me.g2Insert.TabIndex = 9
        Me.g2Insert.Text = "Insert"
        '
        'g2Edit
        '
        Me.g2Edit.Location = New System.Drawing.Point(464, 488)
        Me.g2Edit.Name = "g2Edit"
        Me.g2Edit.Size = New System.Drawing.Size(57, 24)
        Me.g2Edit.TabIndex = 10
        Me.g2Edit.Text = "Edit"
        '
        'g2Delete
        '
        Me.g2Delete.Location = New System.Drawing.Point(527, 488)
        Me.g2Delete.Name = "g2Delete"
        Me.g2Delete.Size = New System.Drawing.Size(57, 24)
        Me.g2Delete.TabIndex = 11
        Me.g2Delete.Text = "Delete"
        '
        'g2OK
        '
        Me.g2OK.Location = New System.Drawing.Point(660, 488)
        Me.g2OK.Name = "g2OK"
        Me.g2OK.Size = New System.Drawing.Size(57, 24)
        Me.g2OK.TabIndex = 12
        Me.g2OK.Text = "OK"
        '
        'g2Cancel
        '
        Me.g2Cancel.Location = New System.Drawing.Point(723, 488)
        Me.g2Cancel.Name = "g2Cancel"
        Me.g2Cancel.Size = New System.Drawing.Size(57, 24)
        Me.g2Cancel.TabIndex = 13
        Me.g2Cancel.Text = "Cancel"
        '
        'g2Options
        '
        Me.g2Options.Location = New System.Drawing.Point(590, 488)
        Me.g2Options.Name = "g2Options"
        Me.g2Options.Size = New System.Drawing.Size(57, 24)
        Me.g2Options.TabIndex = 14
        Me.g2Options.Text = "Alphabetize"
        '
        'PickLister
        '
        Me.AutoScaleBaseSize = New System.Drawing.Size(5, 13)
        Me.ClientSize = New System.Drawing.Size(792, 566)
        Me.Controls.Add(Me.g2Options)
        Me.Controls.Add(Me.g2Cancel)
        Me.Controls.Add(Me.g2OK)
        Me.Controls.Add(Me.g2Delete)
        Me.Controls.Add(Me.g2Edit)
        Me.Controls.Add(Me.g2Insert)
        Me.Controls.Add(Me.DataGrid2)
        Me.Controls.Add(Me.DataGrid1)
        Me.Icon = CType(resources.GetObject("$this.Icon"), System.Drawing.Icon)
        Me.Name = "PickLister"
        Me.Text = "Form1"
        Me.Controls.SetChildIndex(Me.btnOK, 0)
        Me.Controls.SetChildIndex(Me.btnCancel, 0)
        Me.Controls.SetChildIndex(Me.btnApply, 0)
        Me.Controls.SetChildIndex(Me.btnSpellChkr, 0)
        Me.Controls.SetChildIndex(Me.DataGrid1, 0)
        Me.Controls.SetChildIndex(Me.DataGrid2, 0)
        Me.Controls.SetChildIndex(Me.g2Insert, 0)
        Me.Controls.SetChildIndex(Me.g2Edit, 0)
        Me.Controls.SetChildIndex(Me.g2Delete, 0)
        Me.Controls.SetChildIndex(Me.g2OK, 0)
        Me.Controls.SetChildIndex(Me.g2Cancel, 0)
        Me.Controls.SetChildIndex(Me.g2Options, 0)
        CType(Me.DataGrid1, System.ComponentModel.ISupportInitialize).EndInit()
        CType(Me.DataGrid2, System.ComponentModel.ISupportInitialize).EndInit()
        Me.ResumeLayout(False)

    End Sub


End Class
