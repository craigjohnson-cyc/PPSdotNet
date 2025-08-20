<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class cntGoals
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
        Me.Label3 = New System.Windows.Forms.Label()
        Me.Label2 = New System.Windows.Forms.Label()
        Me.Label1 = New System.Windows.Forms.Label()
        Me.Edit3 = New System.Windows.Forms.TextBox()
        Me.Edit2 = New System.Windows.Forms.TextBox()
        Me.Edit1 = New System.Windows.Forms.TextBox()
        Me.btnSpellChkr = New System.Windows.Forms.Button()
        Me.btnApply = New System.Windows.Forms.Button()
        Me.btnCancel = New System.Windows.Forms.Button()
        Me.btnOK = New System.Windows.Forms.Button()
        Me.GSel1 = New PPSmain.GSel()
        Me.GSel2 = New PPSmain.GSel()
        Me.SuspendLayout()
        '
        'Label3
        '
        Me.Label3.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label3.Location = New System.Drawing.Point(10, 277)
        Me.Label3.Name = "Label3"
        Me.Label3.Size = New System.Drawing.Size(368, 24)
        Me.Label3.TabIndex = 42
        Me.Label3.Text = "Notes"
        Me.Label3.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label2
        '
        Me.Label2.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label2.Location = New System.Drawing.Point(418, 149)
        Me.Label2.Name = "Label2"
        Me.Label2.Size = New System.Drawing.Size(368, 24)
        Me.Label2.TabIndex = 41
        Me.Label2.Text = "Goal as stated by people close to"
        Me.Label2.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label1
        '
        Me.Label1.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label1.Location = New System.Drawing.Point(10, 149)
        Me.Label1.Name = "Label1"
        Me.Label1.Size = New System.Drawing.Size(368, 24)
        Me.Label1.TabIndex = 40
        Me.Label1.Text = "Goal as stated by people close to"
        Me.Label1.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Edit3
        '
        Me.Edit3.AcceptsReturn = True
        Me.Edit3.AcceptsTab = True
        Me.Edit3.Location = New System.Drawing.Point(10, 309)
        Me.Edit3.Multiline = True
        Me.Edit3.Name = "Edit3"
        Me.Edit3.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.Edit3.Size = New System.Drawing.Size(776, 88)
        Me.Edit3.TabIndex = 38
        Me.Edit3.Text = "Edit3"
        '
        'Edit2
        '
        Me.Edit2.AcceptsReturn = True
        Me.Edit2.AcceptsTab = True
        Me.Edit2.Location = New System.Drawing.Point(418, 181)
        Me.Edit2.Multiline = True
        Me.Edit2.Name = "Edit2"
        Me.Edit2.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.Edit2.Size = New System.Drawing.Size(368, 88)
        Me.Edit2.TabIndex = 37
        Me.Edit2.Text = "Edit2"
        '
        'Edit1
        '
        Me.Edit1.AcceptsReturn = True
        Me.Edit1.AcceptsTab = True
        Me.Edit1.Location = New System.Drawing.Point(10, 181)
        Me.Edit1.Multiline = True
        Me.Edit1.Name = "Edit1"
        Me.Edit1.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.Edit1.Size = New System.Drawing.Size(368, 88)
        Me.Edit1.TabIndex = 36
        Me.Edit1.Text = "Edit1"
        '
        'btnSpellChkr
        '
        Me.btnSpellChkr.Font = New System.Drawing.Font("Wingdings 2", 14.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(2, Byte))
        Me.btnSpellChkr.Location = New System.Drawing.Point(551, 570)
        Me.btnSpellChkr.Name = "btnSpellChkr"
        Me.btnSpellChkr.Size = New System.Drawing.Size(24, 23)
        Me.btnSpellChkr.TabIndex = 57
        Me.btnSpellChkr.Text = "P"
        '
        'btnApply
        '
        Me.btnApply.Location = New System.Drawing.Point(569, 570)
        Me.btnApply.Name = "btnApply"
        Me.btnApply.Size = New System.Drawing.Size(75, 23)
        Me.btnApply.TabIndex = 54
        Me.btnApply.Text = "Apply"
        '
        'btnCancel
        '
        Me.btnCancel.DialogResult = System.Windows.Forms.DialogResult.Cancel
        Me.btnCancel.Location = New System.Drawing.Point(719, 570)
        Me.btnCancel.Name = "btnCancel"
        Me.btnCancel.Size = New System.Drawing.Size(75, 23)
        Me.btnCancel.TabIndex = 56
        Me.btnCancel.Text = "Cancel"
        '
        'btnOK
        '
        Me.btnOK.Location = New System.Drawing.Point(644, 570)
        Me.btnOK.Name = "btnOK"
        Me.btnOK.Size = New System.Drawing.Size(75, 23)
        Me.btnOK.TabIndex = 55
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
        Me.GSel1.Location = New System.Drawing.Point(10, 4)
        Me.GSel1.MinimumSize = New System.Drawing.Size(200, 50)
        Me.GSel1.Name = "GSel1"
        Me.GSel1.Size = New System.Drawing.Size(776, 149)
        Me.GSel1.TabIndex = 58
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
        Me.GSel2.Location = New System.Drawing.Point(10, 404)
        Me.GSel2.MinimumSize = New System.Drawing.Size(200, 50)
        Me.GSel2.Name = "GSel2"
        Me.GSel2.Size = New System.Drawing.Size(776, 160)
        Me.GSel2.TabIndex = 59
        '
        'cntGoals
        '
        Me.AutoScaleDimensions = New System.Drawing.SizeF(6.0!, 13.0!)
        Me.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font
        Me.Controls.Add(Me.GSel2)
        Me.Controls.Add(Me.GSel1)
        Me.Controls.Add(Me.btnSpellChkr)
        Me.Controls.Add(Me.btnApply)
        Me.Controls.Add(Me.btnCancel)
        Me.Controls.Add(Me.btnOK)
        Me.Controls.Add(Me.Label3)
        Me.Controls.Add(Me.Label2)
        Me.Controls.Add(Me.Label1)
        Me.Controls.Add(Me.Edit3)
        Me.Controls.Add(Me.Edit2)
        Me.Controls.Add(Me.Edit1)
        Me.Name = "cntGoals"
        Me.Size = New System.Drawing.Size(800, 600)
        Me.ResumeLayout(False)
        Me.PerformLayout()

    End Sub
    Friend WithEvents Label3 As System.Windows.Forms.Label
    Friend WithEvents Label2 As System.Windows.Forms.Label
    Friend WithEvents Label1 As System.Windows.Forms.Label
    Friend WithEvents Edit3 As System.Windows.Forms.TextBox
    Friend WithEvents Edit2 As System.Windows.Forms.TextBox
    Friend WithEvents Edit1 As System.Windows.Forms.TextBox
    Friend WithEvents GSel1 As PPSmain.GSel
    Friend WithEvents GSel2 As PPSmain.GSel
    Friend WithEvents btnSpellChkr As System.Windows.Forms.Button
    Friend WithEvents btnApply As System.Windows.Forms.Button
    Friend WithEvents btnCancel As System.Windows.Forms.Button
    Friend WithEvents btnOK As System.Windows.Forms.Button

End Class
