<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class cntRecommendations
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
        Me.Picfly1 = New System.Windows.Forms.ComboBox()
        Me.Combo1 = New System.Windows.Forms.ComboBox()
        Me.Edit2 = New PPSmain.HTextBox()
        Me.Edit1 = New PPSmain.HTextBox()
        Me.Text1 = New PPSmain.HTextBox()
        Me.Label5 = New System.Windows.Forms.Label()
        Me.Label4 = New System.Windows.Forms.Label()
        Me.Label3 = New System.Windows.Forms.Label()
        Me.Label2 = New System.Windows.Forms.Label()
        Me.Label1 = New System.Windows.Forms.Label()
        Me.btnSpellChkr = New System.Windows.Forms.Button()
        Me.btnApply = New System.Windows.Forms.Button()
        Me.btnCancel = New System.Windows.Forms.Button()
        Me.btnOK = New System.Windows.Forms.Button()
        Me.GSel1 = New PPSmain.GSel()
        Me.SuspendLayout()
        '
        'Picfly1
        '
        Me.Picfly1.FormattingEnabled = True
        Me.Picfly1.Location = New System.Drawing.Point(483, 528)
        Me.Picfly1.Name = "Picfly1"
        Me.Picfly1.Size = New System.Drawing.Size(284, 21)
        Me.Picfly1.TabIndex = 89
        '
        'Combo1
        '
        Me.Combo1.FormattingEnabled = True
        Me.Combo1.Location = New System.Drawing.Point(117, 528)
        Me.Combo1.Name = "Combo1"
        Me.Combo1.Size = New System.Drawing.Size(274, 21)
        Me.Combo1.TabIndex = 88
        '
        'Edit2
        '
        Me.Edit2.AcceptsReturn = True
        Me.Edit2.AcceptsTab = True
        Me.Edit2.Location = New System.Drawing.Point(413, 268)
        Me.Edit2.Multiline = True
        Me.Edit2.Name = "Edit2"
        Me.Edit2.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.Edit2.Size = New System.Drawing.Size(372, 249)
        Me.Edit2.TabIndex = 87
        '
        'Edit1
        '
        Me.Edit1.AcceptsReturn = True
        Me.Edit1.AcceptsTab = True
        Me.Edit1.Location = New System.Drawing.Point(17, 268)
        Me.Edit1.Multiline = True
        Me.Edit1.Name = "Edit1"
        Me.Edit1.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.Edit1.Size = New System.Drawing.Size(375, 249)
        Me.Edit1.TabIndex = 86
        '
        'Text1
        '
        Me.Text1.Location = New System.Drawing.Point(72, 219)
        Me.Text1.Name = "Text1"
        Me.Text1.Size = New System.Drawing.Size(667, 20)
        Me.Text1.TabIndex = 85
        '
        'Label5
        '
        Me.Label5.AutoSize = True
        Me.Label5.Location = New System.Drawing.Point(410, 528)
        Me.Label5.Name = "Label5"
        Me.Label5.Size = New System.Drawing.Size(52, 13)
        Me.Label5.TabIndex = 84
        Me.Label5.Text = "Discipline"
        Me.Label5.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label4
        '
        Me.Label4.AutoSize = True
        Me.Label4.Location = New System.Drawing.Point(11, 528)
        Me.Label4.Name = "Label4"
        Me.Label4.Size = New System.Drawing.Size(93, 13)
        Me.Label4.TabIndex = 83
        Me.Label4.Text = "Recommended by"
        Me.Label4.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label3
        '
        Me.Label3.AutoSize = True
        Me.Label3.Location = New System.Drawing.Point(410, 252)
        Me.Label3.Name = "Label3"
        Me.Label3.Size = New System.Drawing.Size(52, 13)
        Me.Label3.TabIndex = 82
        Me.Label3.Text = "Rationale"
        '
        'Label2
        '
        Me.Label2.AutoSize = True
        Me.Label2.Location = New System.Drawing.Point(14, 252)
        Me.Label2.Name = "Label2"
        Me.Label2.Size = New System.Drawing.Size(90, 13)
        Me.Label2.TabIndex = 81
        Me.Label2.Text = "Recommendation"
        '
        'Label1
        '
        Me.Label1.AutoSize = True
        Me.Label1.Location = New System.Drawing.Point(23, 219)
        Me.Label1.Name = "Label1"
        Me.Label1.Size = New System.Drawing.Size(41, 13)
        Me.Label1.TabIndex = 80
        Me.Label1.Text = "Source"
        Me.Label1.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'btnSpellChkr
        '
        Me.btnSpellChkr.Font = New System.Drawing.Font("Wingdings 2", 14.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(2, Byte))
        Me.btnSpellChkr.Location = New System.Drawing.Point(545, 575)
        Me.btnSpellChkr.Name = "btnSpellChkr"
        Me.btnSpellChkr.Size = New System.Drawing.Size(24, 23)
        Me.btnSpellChkr.TabIndex = 94
        Me.btnSpellChkr.Text = "P"
        '
        'btnApply
        '
        Me.btnApply.Location = New System.Drawing.Point(563, 575)
        Me.btnApply.Name = "btnApply"
        Me.btnApply.Size = New System.Drawing.Size(75, 23)
        Me.btnApply.TabIndex = 91
        Me.btnApply.Text = "Apply"
        '
        'btnCancel
        '
        Me.btnCancel.DialogResult = System.Windows.Forms.DialogResult.Cancel
        Me.btnCancel.Location = New System.Drawing.Point(713, 575)
        Me.btnCancel.Name = "btnCancel"
        Me.btnCancel.Size = New System.Drawing.Size(75, 23)
        Me.btnCancel.TabIndex = 93
        Me.btnCancel.Text = "Cancel"
        '
        'btnOK
        '
        Me.btnOK.Location = New System.Drawing.Point(638, 575)
        Me.btnOK.Name = "btnOK"
        Me.btnOK.Size = New System.Drawing.Size(75, 23)
        Me.btnOK.TabIndex = 92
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
        Me.GSel1.Location = New System.Drawing.Point(17, 4)
        Me.GSel1.MinimumSize = New System.Drawing.Size(261, 110)
        Me.GSel1.Name = "GSel1"
        Me.GSel1.Size = New System.Drawing.Size(768, 209)
        Me.GSel1.TabIndex = 95
        '
        'cntRecommendations
        '
        Me.AutoScaleDimensions = New System.Drawing.SizeF(6.0!, 13.0!)
        Me.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font
        Me.Controls.Add(Me.GSel1)
        Me.Controls.Add(Me.btnSpellChkr)
        Me.Controls.Add(Me.btnApply)
        Me.Controls.Add(Me.btnCancel)
        Me.Controls.Add(Me.btnOK)
        Me.Controls.Add(Me.Picfly1)
        Me.Controls.Add(Me.Combo1)
        Me.Controls.Add(Me.Edit2)
        Me.Controls.Add(Me.Edit1)
        Me.Controls.Add(Me.Text1)
        Me.Controls.Add(Me.Label5)
        Me.Controls.Add(Me.Label4)
        Me.Controls.Add(Me.Label3)
        Me.Controls.Add(Me.Label2)
        Me.Controls.Add(Me.Label1)
        Me.Name = "cntRecommendations"
        Me.Size = New System.Drawing.Size(800, 600)
        Me.ResumeLayout(False)
        Me.PerformLayout()

    End Sub
    Friend WithEvents Picfly1 As System.Windows.Forms.ComboBox
    Friend WithEvents Combo1 As System.Windows.Forms.ComboBox
    Friend WithEvents Edit2 As PPSmain.HTextBox
    Friend WithEvents Edit1 As PPSmain.HTextBox
    Friend WithEvents Text1 As PPSmain.HTextBox
    Friend WithEvents Label5 As System.Windows.Forms.Label
    Friend WithEvents Label4 As System.Windows.Forms.Label
    Friend WithEvents Label3 As System.Windows.Forms.Label
    Friend WithEvents Label2 As System.Windows.Forms.Label
    Friend WithEvents Label1 As System.Windows.Forms.Label
    Friend WithEvents GSel1 As PPSmain.GSel
    Friend WithEvents btnSpellChkr As System.Windows.Forms.Button
    Friend WithEvents btnApply As System.Windows.Forms.Button
    Friend WithEvents btnCancel As System.Windows.Forms.Button
    Friend WithEvents btnOK As System.Windows.Forms.Button

End Class
