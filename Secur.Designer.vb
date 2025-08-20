<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class Secur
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
        Me.g1_Custom = New System.Windows.Forms.Button
        Me.g1_Options = New System.Windows.Forms.Button
        Me.g1_Cancel = New System.Windows.Forms.Button
        Me.g1_OK = New System.Windows.Forms.Button
        Me.g1_Delete = New System.Windows.Forms.Button
        Me.g1_Edit = New System.Windows.Forms.Button
        Me.g1_Insert = New System.Windows.Forms.Button
        Me.DataGrid1 = New System.Windows.Forms.DataGrid
        Me.DataGrid2 = New System.Windows.Forms.DataGrid
        CType(Me.DataGrid1, System.ComponentModel.ISupportInitialize).BeginInit()
        CType(Me.DataGrid2, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.SuspendLayout()
        '
        'g1_Custom
        '
        Me.g1_Custom.Location = New System.Drawing.Point(256, 498)
        Me.g1_Custom.Name = "g1_Custom"
        Me.g1_Custom.Size = New System.Drawing.Size(40, 23)
        Me.g1_Custom.TabIndex = 33
        Me.g1_Custom.Text = "Custom"
        Me.g1_Custom.UseVisualStyleBackColor = True
        '
        'g1_Options
        '
        Me.g1_Options.Location = New System.Drawing.Point(217, 498)
        Me.g1_Options.Name = "g1_Options"
        Me.g1_Options.Size = New System.Drawing.Size(40, 23)
        Me.g1_Options.TabIndex = 32
        Me.g1_Options.Text = "Options"
        Me.g1_Options.UseVisualStyleBackColor = True
        '
        'g1_Cancel
        '
        Me.g1_Cancel.Location = New System.Drawing.Point(158, 498)
        Me.g1_Cancel.Name = "g1_Cancel"
        Me.g1_Cancel.Size = New System.Drawing.Size(40, 23)
        Me.g1_Cancel.TabIndex = 35
        Me.g1_Cancel.Text = "Cancel"
        Me.g1_Cancel.UseVisualStyleBackColor = True
        '
        'g1_OK
        '
        Me.g1_OK.Location = New System.Drawing.Point(119, 498)
        Me.g1_OK.Name = "g1_OK"
        Me.g1_OK.Size = New System.Drawing.Size(40, 23)
        Me.g1_OK.TabIndex = 34
        Me.g1_OK.Text = "OK"
        Me.g1_OK.UseVisualStyleBackColor = True
        '
        'g1_Delete
        '
        Me.g1_Delete.Location = New System.Drawing.Point(80, 498)
        Me.g1_Delete.Name = "g1_Delete"
        Me.g1_Delete.Size = New System.Drawing.Size(40, 23)
        Me.g1_Delete.TabIndex = 31
        Me.g1_Delete.Text = "Delete"
        Me.g1_Delete.UseVisualStyleBackColor = True
        '
        'g1_Edit
        '
        Me.g1_Edit.Location = New System.Drawing.Point(41, 498)
        Me.g1_Edit.Name = "g1_Edit"
        Me.g1_Edit.Size = New System.Drawing.Size(40, 23)
        Me.g1_Edit.TabIndex = 30
        Me.g1_Edit.Text = "Edit"
        Me.g1_Edit.UseVisualStyleBackColor = True
        '
        'g1_Insert
        '
        Me.g1_Insert.Location = New System.Drawing.Point(1, 498)
        Me.g1_Insert.Name = "g1_Insert"
        Me.g1_Insert.Size = New System.Drawing.Size(40, 23)
        Me.g1_Insert.TabIndex = 29
        Me.g1_Insert.Text = "Insert"
        Me.g1_Insert.UseVisualStyleBackColor = True
        '
        'DataGrid1
        '
        Me.DataGrid1.BackgroundColor = System.Drawing.SystemColors.Control
        Me.DataGrid1.DataMember = ""
        Me.DataGrid1.HeaderForeColor = System.Drawing.SystemColors.ControlText
        Me.DataGrid1.Location = New System.Drawing.Point(1, 3)
        Me.DataGrid1.Name = "DataGrid1"
        Me.DataGrid1.Size = New System.Drawing.Size(303, 494)
        Me.DataGrid1.TabIndex = 36
        '
        'DataGrid2
        '
        Me.DataGrid2.BackgroundColor = System.Drawing.SystemColors.Control
        Me.DataGrid2.DataMember = ""
        Me.DataGrid2.HeaderForeColor = System.Drawing.SystemColors.ControlText
        Me.DataGrid2.Location = New System.Drawing.Point(310, 3)
        Me.DataGrid2.Name = "DataGrid2"
        Me.DataGrid2.Size = New System.Drawing.Size(476, 518)
        Me.DataGrid2.TabIndex = 37
        '
        'Secur
        '
        Me.ClientSize = New System.Drawing.Size(794, 568)
        Me.Controls.Add(Me.DataGrid2)
        Me.Controls.Add(Me.g1_Custom)
        Me.Controls.Add(Me.g1_Options)
        Me.Controls.Add(Me.g1_Cancel)
        Me.Controls.Add(Me.g1_OK)
        Me.Controls.Add(Me.g1_Delete)
        Me.Controls.Add(Me.g1_Edit)
        Me.Controls.Add(Me.g1_Insert)
        Me.Controls.Add(Me.DataGrid1)
        Me.Name = "Secur"
        Me.Controls.SetChildIndex(Me.btnOK, 0)
        Me.Controls.SetChildIndex(Me.btnCancel, 0)
        Me.Controls.SetChildIndex(Me.btnApply, 0)
        Me.Controls.SetChildIndex(Me.btnSpellChkr, 0)
        Me.Controls.SetChildIndex(Me.DataGrid1, 0)
        Me.Controls.SetChildIndex(Me.g1_Insert, 0)
        Me.Controls.SetChildIndex(Me.g1_Edit, 0)
        Me.Controls.SetChildIndex(Me.g1_Delete, 0)
        Me.Controls.SetChildIndex(Me.g1_OK, 0)
        Me.Controls.SetChildIndex(Me.g1_Cancel, 0)
        Me.Controls.SetChildIndex(Me.g1_Options, 0)
        Me.Controls.SetChildIndex(Me.g1_Custom, 0)
        Me.Controls.SetChildIndex(Me.DataGrid2, 0)
        CType(Me.DataGrid1, System.ComponentModel.ISupportInitialize).EndInit()
        CType(Me.DataGrid2, System.ComponentModel.ISupportInitialize).EndInit()
        Me.ResumeLayout(False)

    End Sub
    Friend WithEvents g1_Custom As System.Windows.Forms.Button
    Friend WithEvents g1_Options As System.Windows.Forms.Button
    Friend WithEvents g1_Cancel As System.Windows.Forms.Button
    Friend WithEvents g1_OK As System.Windows.Forms.Button
    Friend WithEvents g1_Delete As System.Windows.Forms.Button
    Friend WithEvents g1_Edit As System.Windows.Forms.Button
    Friend WithEvents g1_Insert As System.Windows.Forms.Button
    Friend WithEvents DataGrid1 As System.Windows.Forms.DataGrid
    Friend WithEvents DataGrid2 As System.Windows.Forms.DataGrid

End Class
