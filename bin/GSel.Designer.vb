<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class GSel
    Inherits System.Windows.Forms.UserControl

    'UserControl overrides dispose to clean up the component list.
    <System.Diagnostics.DebuggerNonUserCode()> _
    Protected Overrides Sub Dispose(ByVal disposing As Boolean)
        Try
            If disposing AndAlso components IsNot Nothing Then
                components.Dispose()
            End If
        Finally
            MyBase.Dispose(disposing)
        End Try
    End Sub

    'Required by the Windows Form Designer
    Private components As System.ComponentModel.IContainer

    'NOTE: The following procedure is required by the Windows Form Designer
    'It can be modified using the Windows Form Designer.  
    'Do not modify it using the code editor.
    <System.Diagnostics.DebuggerStepThrough()> _
    Private Sub InitializeComponent()
        Me.gCustom = New System.Windows.Forms.Button()
        Me.gOptions = New System.Windows.Forms.Button()
        Me.gCancel = New System.Windows.Forms.Button()
        Me.gOK = New System.Windows.Forms.Button()
        Me.gDelete = New System.Windows.Forms.Button()
        Me.gEdit = New System.Windows.Forms.Button()
        Me.gInsert = New System.Windows.Forms.Button()
        Me.DataGrid = New System.Windows.Forms.DataGrid()
        CType(Me.DataGrid, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.SuspendLayout()
        '
        'gCustom
        '
        Me.gCustom.Anchor = CType(((System.Windows.Forms.AnchorStyles.Bottom Or System.Windows.Forms.AnchorStyles.Left) _
                    Or System.Windows.Forms.AnchorStyles.Right), System.Windows.Forms.AnchorStyles)
        Me.gCustom.AutoSizeMode = System.Windows.Forms.AutoSizeMode.GrowAndShrink
        Me.gCustom.Location = New System.Drawing.Point(174, 54)
        Me.gCustom.Name = "gCustom"
        Me.gCustom.Size = New System.Drawing.Size(16, 23)
        Me.gCustom.TabIndex = 68
        Me.gCustom.Text = "Custom"
        Me.gCustom.UseVisualStyleBackColor = True
        '
        'gOptions
        '
        Me.gOptions.Anchor = CType(((System.Windows.Forms.AnchorStyles.Bottom Or System.Windows.Forms.AnchorStyles.Left) _
                    Or System.Windows.Forms.AnchorStyles.Right), System.Windows.Forms.AnchorStyles)
        Me.gOptions.AutoSizeMode = System.Windows.Forms.AutoSizeMode.GrowAndShrink
        Me.gOptions.Location = New System.Drawing.Point(145, 54)
        Me.gOptions.Name = "gOptions"
        Me.gOptions.Size = New System.Drawing.Size(16, 23)
        Me.gOptions.TabIndex = 67
        Me.gOptions.Text = "Options"
        Me.gOptions.UseVisualStyleBackColor = True
        '
        'gCancel
        '
        Me.gCancel.Anchor = CType(((System.Windows.Forms.AnchorStyles.Bottom Or System.Windows.Forms.AnchorStyles.Left) _
                    Or System.Windows.Forms.AnchorStyles.Right), System.Windows.Forms.AnchorStyles)
        Me.gCancel.AutoSizeMode = System.Windows.Forms.AutoSizeMode.GrowAndShrink
        Me.gCancel.Location = New System.Drawing.Point(116, 54)
        Me.gCancel.Name = "gCancel"
        Me.gCancel.Size = New System.Drawing.Size(16, 23)
        Me.gCancel.TabIndex = 66
        Me.gCancel.Text = "Cancel"
        Me.gCancel.UseVisualStyleBackColor = True
        '
        'gOK
        '
        Me.gOK.Anchor = CType(((System.Windows.Forms.AnchorStyles.Bottom Or System.Windows.Forms.AnchorStyles.Left) _
                    Or System.Windows.Forms.AnchorStyles.Right), System.Windows.Forms.AnchorStyles)
        Me.gOK.AutoSizeMode = System.Windows.Forms.AutoSizeMode.GrowAndShrink
        Me.gOK.Location = New System.Drawing.Point(87, 54)
        Me.gOK.Name = "gOK"
        Me.gOK.Size = New System.Drawing.Size(16, 23)
        Me.gOK.TabIndex = 65
        Me.gOK.Text = "OK"
        Me.gOK.UseVisualStyleBackColor = True
        '
        'gDelete
        '
        Me.gDelete.Anchor = CType(((System.Windows.Forms.AnchorStyles.Bottom Or System.Windows.Forms.AnchorStyles.Left) _
                    Or System.Windows.Forms.AnchorStyles.Right), System.Windows.Forms.AnchorStyles)
        Me.gDelete.AutoSizeMode = System.Windows.Forms.AutoSizeMode.GrowAndShrink
        Me.gDelete.Location = New System.Drawing.Point(58, 54)
        Me.gDelete.Name = "gDelete"
        Me.gDelete.Size = New System.Drawing.Size(16, 23)
        Me.gDelete.TabIndex = 64
        Me.gDelete.Text = "Delete"
        Me.gDelete.UseVisualStyleBackColor = True
        '
        'gEdit
        '
        Me.gEdit.Anchor = CType(((System.Windows.Forms.AnchorStyles.Bottom Or System.Windows.Forms.AnchorStyles.Left) _
                    Or System.Windows.Forms.AnchorStyles.Right), System.Windows.Forms.AnchorStyles)
        Me.gEdit.AutoSizeMode = System.Windows.Forms.AutoSizeMode.GrowAndShrink
        Me.gEdit.Location = New System.Drawing.Point(29, 54)
        Me.gEdit.Name = "gEdit"
        Me.gEdit.Size = New System.Drawing.Size(16, 23)
        Me.gEdit.TabIndex = 63
        Me.gEdit.Text = "Edit"
        Me.gEdit.UseVisualStyleBackColor = True
        '
        'gInsert
        '
        Me.gInsert.Anchor = CType(((System.Windows.Forms.AnchorStyles.Bottom Or System.Windows.Forms.AnchorStyles.Left) _
                    Or System.Windows.Forms.AnchorStyles.Right), System.Windows.Forms.AnchorStyles)
        Me.gInsert.AutoSizeMode = System.Windows.Forms.AutoSizeMode.GrowAndShrink
        Me.gInsert.Location = New System.Drawing.Point(0, 54)
        Me.gInsert.Name = "gInsert"
        Me.gInsert.Size = New System.Drawing.Size(16, 23)
        Me.gInsert.TabIndex = 62
        Me.gInsert.Text = "Insert"
        Me.gInsert.UseVisualStyleBackColor = True
        '
        'DataGrid
        '
        Me.DataGrid.Anchor = CType((((System.Windows.Forms.AnchorStyles.Top Or System.Windows.Forms.AnchorStyles.Bottom) _
                    Or System.Windows.Forms.AnchorStyles.Left) _
                    Or System.Windows.Forms.AnchorStyles.Right), System.Windows.Forms.AnchorStyles)
        Me.DataGrid.BackgroundColor = System.Drawing.SystemColors.Control
        Me.DataGrid.DataMember = ""
        Me.DataGrid.HeaderForeColor = System.Drawing.SystemColors.ControlText
        Me.DataGrid.Location = New System.Drawing.Point(-1, 2)
        Me.DataGrid.Name = "DataGrid"
        Me.DataGrid.Size = New System.Drawing.Size(193, 50)
        Me.DataGrid.TabIndex = 61
        '
        'GSel
        '
        Me.AutoScaleDimensions = New System.Drawing.SizeF(6.0!, 13.0!)
        Me.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font
        Me.AutoScroll = True
        Me.AutoSizeMode = System.Windows.Forms.AutoSizeMode.GrowAndShrink
        Me.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D
        Me.Controls.Add(Me.gCustom)
        Me.Controls.Add(Me.gOptions)
        Me.Controls.Add(Me.gCancel)
        Me.Controls.Add(Me.gOK)
        Me.Controls.Add(Me.gDelete)
        Me.Controls.Add(Me.gEdit)
        Me.Controls.Add(Me.gInsert)
        Me.Controls.Add(Me.DataGrid)
        Me.MinimumSize = New System.Drawing.Size(200, 50)
        Me.Name = "GSel"
        Me.Size = New System.Drawing.Size(196, 82)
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
