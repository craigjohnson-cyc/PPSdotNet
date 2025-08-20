<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class cntTemplateScreen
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
        Me.ListBox1 = New System.Windows.Forms.ListBox()
        Me.btnSpellChkr = New System.Windows.Forms.Button()
        Me.btnApply = New System.Windows.Forms.Button()
        Me.btnCancel = New System.Windows.Forms.Button()
        Me.btnOK = New System.Windows.Forms.Button()
        Me.GSel1 = New PPSmain.GSel()
        Me.GSel2 = New PPSmain.GSel()
        Me.SuspendLayout()
        '
        'ListBox1
        '
        Me.ListBox1.FormattingEnabled = True
        Me.ListBox1.Location = New System.Drawing.Point(12, 47)
        Me.ListBox1.Name = "ListBox1"
        Me.ListBox1.Size = New System.Drawing.Size(405, 173)
        Me.ListBox1.TabIndex = 62
        '
        'btnSpellChkr
        '
        Me.btnSpellChkr.Font = New System.Drawing.Font("Wingdings 2", 14.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(2, Byte))
        Me.btnSpellChkr.Location = New System.Drawing.Point(555, 575)
        Me.btnSpellChkr.Name = "btnSpellChkr"
        Me.btnSpellChkr.Size = New System.Drawing.Size(24, 23)
        Me.btnSpellChkr.TabIndex = 70
        Me.btnSpellChkr.Text = "P"
        '
        'btnApply
        '
        Me.btnApply.Location = New System.Drawing.Point(573, 575)
        Me.btnApply.Name = "btnApply"
        Me.btnApply.Size = New System.Drawing.Size(75, 23)
        Me.btnApply.TabIndex = 67
        Me.btnApply.Text = "Apply"
        '
        'btnCancel
        '
        Me.btnCancel.DialogResult = System.Windows.Forms.DialogResult.Cancel
        Me.btnCancel.Location = New System.Drawing.Point(723, 575)
        Me.btnCancel.Name = "btnCancel"
        Me.btnCancel.Size = New System.Drawing.Size(75, 23)
        Me.btnCancel.TabIndex = 69
        Me.btnCancel.Text = "Cancel"
        '
        'btnOK
        '
        Me.btnOK.Location = New System.Drawing.Point(648, 575)
        Me.btnOK.Name = "btnOK"
        Me.btnOK.Size = New System.Drawing.Size(75, 23)
        Me.btnOK.TabIndex = 68
        Me.btnOK.Text = "OK"
        '
        'GSel1
        '
        Me.GSel1.AutoScroll = True
        Me.GSel1.AutoSizeMode = System.Windows.Forms.AutoSizeMode.GrowAndShrink
        Me.GSel1.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D
        Me.GSel1.HasCancel = True
        Me.GSel1.HasCustom = False
        Me.GSel1.HasDelete = True
        Me.GSel1.HasEdit = True
        Me.GSel1.HasInsert = True
        Me.GSel1.HasOk = True
        Me.GSel1.HasOptions = False
        Me.GSel1.Location = New System.Drawing.Point(12, 227)
        Me.GSel1.MinimumSize = New System.Drawing.Size(200, 50)
        Me.GSel1.Name = "GSel1"
        Me.GSel1.Size = New System.Drawing.Size(776, 159)
        Me.GSel1.TabIndex = 71
        '
        'GSel2
        '
        Me.GSel2.AutoScroll = True
        Me.GSel2.AutoSizeMode = System.Windows.Forms.AutoSizeMode.GrowAndShrink
        Me.GSel2.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D
        Me.GSel2.HasCancel = True
        Me.GSel2.HasCustom = False
        Me.GSel2.HasDelete = True
        Me.GSel2.HasEdit = True
        Me.GSel2.HasInsert = True
        Me.GSel2.HasOk = True
        Me.GSel2.HasOptions = False
        Me.GSel2.Location = New System.Drawing.Point(12, 393)
        Me.GSel2.MinimumSize = New System.Drawing.Size(200, 50)
        Me.GSel2.Name = "GSel2"
        Me.GSel2.Size = New System.Drawing.Size(776, 176)
        Me.GSel2.TabIndex = 72
        '
        'cntTemplateScreen
        '
        Me.AutoScaleDimensions = New System.Drawing.SizeF(6.0!, 13.0!)
        Me.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font
        Me.Controls.Add(Me.GSel2)
        Me.Controls.Add(Me.GSel1)
        Me.Controls.Add(Me.btnSpellChkr)
        Me.Controls.Add(Me.btnApply)
        Me.Controls.Add(Me.btnCancel)
        Me.Controls.Add(Me.btnOK)
        Me.Controls.Add(Me.ListBox1)
        Me.Name = "cntTemplateScreen"
        Me.Size = New System.Drawing.Size(800, 600)
        Me.ResumeLayout(False)

    End Sub
    Friend WithEvents ListBox1 As System.Windows.Forms.ListBox
    Friend WithEvents GSel1 As PPSmain.GSel
    Friend WithEvents GSel2 As PPSmain.GSel
    Friend WithEvents btnSpellChkr As System.Windows.Forms.Button
    Friend WithEvents btnApply As System.Windows.Forms.Button
    Friend WithEvents btnCancel As System.Windows.Forms.Button
    Friend WithEvents btnOK As System.Windows.Forms.Button

End Class
