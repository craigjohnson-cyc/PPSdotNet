<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class gsel
    Inherits System.Windows.Forms.UserControl

    'UserControl overrides dispose to clean up the component list.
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
        Me.gCustom = New System.Windows.Forms.Button
        Me.gOptions = New System.Windows.Forms.Button
        Me.gCancel = New System.Windows.Forms.Button
        Me.gOK = New System.Windows.Forms.Button
        Me.gDelete = New System.Windows.Forms.Button
        Me.gEdit = New System.Windows.Forms.Button
        Me.gInsert = New System.Windows.Forms.Button
        Me.DataGrid = New System.Windows.Forms.DataGrid
        CType(Me.DataGrid, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.SuspendLayout()
        '
        'gCustom
        '
        Me.gCustom.Location = New System.Drawing.Point(118, 132)
        Me.gCustom.Name = "gCustom"
        Me.gCustom.Size = New System.Drawing.Size(30, 24)
        Me.gCustom.TabIndex = 55
        Me.gCustom.Text = "Custom"
        '
        'gOptions
        '
        Me.gOptions.Location = New System.Drawing.Point(89, 132)
        Me.gOptions.Name = "gOptions"
        Me.gOptions.Size = New System.Drawing.Size(30, 24)
        Me.gOptions.TabIndex = 54
        Me.gOptions.Text = "Options"
        '
        'gCancel
        '
        Me.gCancel.Location = New System.Drawing.Point(179, 132)
        Me.gCancel.Name = "gCancel"
        Me.gCancel.Size = New System.Drawing.Size(30, 24)
        Me.gCancel.TabIndex = 53
        Me.gCancel.Text = "Cancel"
        '
        'gOK
        '
        Me.gOK.Location = New System.Drawing.Point(148, 132)
        Me.gOK.Name = "gOK"
        Me.gOK.Size = New System.Drawing.Size(30, 24)
        Me.gOK.TabIndex = 52
        Me.gOK.Text = "OK"
        '
        'gDelete
        '
        Me.gDelete.Location = New System.Drawing.Point(59, 132)
        Me.gDelete.Name = "gDelete"
        Me.gDelete.Size = New System.Drawing.Size(30, 24)
        Me.gDelete.TabIndex = 51
        Me.gDelete.Text = "Delete"
        '
        'gEdit
        '
        Me.gEdit.Location = New System.Drawing.Point(29, 132)
        Me.gEdit.Name = "gEdit"
        Me.gEdit.Size = New System.Drawing.Size(30, 24)
        Me.gEdit.TabIndex = 50
        Me.gEdit.Text = "Edit"
        '
        'gInsert
        '
        Me.gInsert.Location = New System.Drawing.Point(0, 132)
        Me.gInsert.Name = "gInsert"
        Me.gInsert.Size = New System.Drawing.Size(30, 24)
        Me.gInsert.TabIndex = 49
        Me.gInsert.Text = "Insert"
        '
        'DataGrid
        '
        Me.DataGrid.BackgroundColor = System.Drawing.SystemColors.Control
        Me.DataGrid.DataMember = ""
        Me.DataGrid.HeaderBackColor = System.Drawing.Color.Red
        Me.DataGrid.HeaderForeColor = System.Drawing.SystemColors.ControlText
        Me.DataGrid.Location = New System.Drawing.Point(0, 0)
        Me.DataGrid.Name = "DataGrid"
        Me.DataGrid.Size = New System.Drawing.Size(206, 132)
        Me.DataGrid.TabIndex = 48
        '
        'gsel
        '
        Me.AutoScaleDimensions = New System.Drawing.SizeF(6.0!, 13.0!)
        Me.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font
        Me.Controls.Add(Me.gCustom)
        Me.Controls.Add(Me.gOptions)
        Me.Controls.Add(Me.gCancel)
        Me.Controls.Add(Me.gOK)
        Me.Controls.Add(Me.gDelete)
        Me.Controls.Add(Me.gEdit)
        Me.Controls.Add(Me.gInsert)
        Me.Controls.Add(Me.DataGrid)
        Me.Name = "gsel"
        Me.Size = New System.Drawing.Size(226, 171)
        CType(Me.DataGrid, System.ComponentModel.ISupportInitialize).EndInit()
        Me.ResumeLayout(False)

    End Sub
    Friend WithEvents gCustom As System.Windows.Forms.Button
    Friend WithEvents gOptions As System.Windows.Forms.Button
    Friend WithEvents gCancel As System.Windows.Forms.Button
    Friend WithEvents gOK As System.Windows.Forms.Button
    Friend WithEvents gDelete As System.Windows.Forms.Button
    Friend WithEvents gEdit As System.Windows.Forms.Button
    Friend WithEvents gInsert As System.Windows.Forms.Button
    Friend WithEvents DataGrid As System.Windows.Forms.DataGrid

End Class
