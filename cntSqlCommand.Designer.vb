<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class cntSqlCommand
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
        Me.Command2 = New System.Windows.Forms.Button()
        Me.Command3 = New System.Windows.Forms.Button()
        Me.Text1 = New System.Windows.Forms.TextBox()
        Me.DataGrid1 = New System.Windows.Forms.DataGrid()
        Me.Edit1 = New System.Windows.Forms.TextBox()
        Me.Label1 = New System.Windows.Forms.Label()
        Me.btnSpellChkr = New System.Windows.Forms.Button()
        Me.btnApply = New System.Windows.Forms.Button()
        Me.btnCancel = New System.Windows.Forms.Button()
        Me.btnOK = New System.Windows.Forms.Button()
        CType(Me.DataGrid1, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.SuspendLayout()
        '
        'Command2
        '
        Me.Command2.Location = New System.Drawing.Point(269, 552)
        Me.Command2.Name = "Command2"
        Me.Command2.Size = New System.Drawing.Size(75, 23)
        Me.Command2.TabIndex = 15
        Me.Command2.Text = "Write Code"
        '
        'Command3
        '
        Me.Command3.Location = New System.Drawing.Point(202, 552)
        Me.Command3.Name = "Command3"
        Me.Command3.Size = New System.Drawing.Size(61, 23)
        Me.Command3.TabIndex = 14
        Me.Command3.Text = "Binary"
        '
        'Text1
        '
        Me.Text1.Location = New System.Drawing.Point(15, 552)
        Me.Text1.Name = "Text1"
        Me.Text1.Size = New System.Drawing.Size(181, 20)
        Me.Text1.TabIndex = 13
        '
        'DataGrid1
        '
        Me.DataGrid1.AllowSorting = False
        Me.DataGrid1.BackgroundColor = System.Drawing.SystemColors.Control
        Me.DataGrid1.DataMember = ""
        Me.DataGrid1.HeaderForeColor = System.Drawing.SystemColors.ControlText
        Me.DataGrid1.Location = New System.Drawing.Point(15, 218)
        Me.DataGrid1.Name = "DataGrid1"
        Me.DataGrid1.Size = New System.Drawing.Size(766, 314)
        Me.DataGrid1.TabIndex = 12
        Me.DataGrid1.Visible = False
        '
        'Edit1
        '
        Me.Edit1.AcceptsReturn = True
        Me.Edit1.AcceptsTab = True
        Me.Edit1.Location = New System.Drawing.Point(15, 45)
        Me.Edit1.Multiline = True
        Me.Edit1.Name = "Edit1"
        Me.Edit1.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.Edit1.Size = New System.Drawing.Size(766, 162)
        Me.Edit1.TabIndex = 11
        '
        'Label1
        '
        Me.Label1.AutoSize = True
        Me.Label1.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label1.Location = New System.Drawing.Point(15, 21)
        Me.Label1.Name = "Label1"
        Me.Label1.Size = New System.Drawing.Size(121, 13)
        Me.Label1.TabIndex = 10
        Me.Label1.Text = "Enter an SQL Command"
        '
        'btnSpellChkr
        '
        Me.btnSpellChkr.Font = New System.Drawing.Font("Wingdings 2", 14.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(2, Byte))
        Me.btnSpellChkr.Location = New System.Drawing.Point(555, 575)
        Me.btnSpellChkr.Name = "btnSpellChkr"
        Me.btnSpellChkr.Size = New System.Drawing.Size(24, 23)
        Me.btnSpellChkr.TabIndex = 23
        Me.btnSpellChkr.Text = "P"
        '
        'btnApply
        '
        Me.btnApply.Location = New System.Drawing.Point(573, 575)
        Me.btnApply.Name = "btnApply"
        Me.btnApply.Size = New System.Drawing.Size(75, 23)
        Me.btnApply.TabIndex = 20
        Me.btnApply.Text = "Apply"
        '
        'btnCancel
        '
        Me.btnCancel.DialogResult = System.Windows.Forms.DialogResult.Cancel
        Me.btnCancel.Location = New System.Drawing.Point(723, 575)
        Me.btnCancel.Name = "btnCancel"
        Me.btnCancel.Size = New System.Drawing.Size(75, 23)
        Me.btnCancel.TabIndex = 22
        Me.btnCancel.Text = "Cancel"
        '
        'btnOK
        '
        Me.btnOK.Location = New System.Drawing.Point(648, 575)
        Me.btnOK.Name = "btnOK"
        Me.btnOK.Size = New System.Drawing.Size(75, 23)
        Me.btnOK.TabIndex = 21
        Me.btnOK.Text = "OK"
        '
        'cntSqlCommand
        '
        Me.AutoScaleDimensions = New System.Drawing.SizeF(6.0!, 13.0!)
        Me.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font
        Me.Controls.Add(Me.btnSpellChkr)
        Me.Controls.Add(Me.btnApply)
        Me.Controls.Add(Me.btnCancel)
        Me.Controls.Add(Me.btnOK)
        Me.Controls.Add(Me.Command2)
        Me.Controls.Add(Me.Command3)
        Me.Controls.Add(Me.Text1)
        Me.Controls.Add(Me.DataGrid1)
        Me.Controls.Add(Me.Edit1)
        Me.Controls.Add(Me.Label1)
        Me.Name = "cntSqlCommand"
        Me.Size = New System.Drawing.Size(800, 600)
        CType(Me.DataGrid1, System.ComponentModel.ISupportInitialize).EndInit()
        Me.ResumeLayout(False)
        Me.PerformLayout()

    End Sub
    Friend WithEvents Command2 As System.Windows.Forms.Button
    Friend WithEvents Command3 As System.Windows.Forms.Button
    Friend WithEvents Text1 As System.Windows.Forms.TextBox
    Friend WithEvents DataGrid1 As System.Windows.Forms.DataGrid
    Friend WithEvents Edit1 As System.Windows.Forms.TextBox
    Friend WithEvents Label1 As System.Windows.Forms.Label
    Friend WithEvents btnSpellChkr As System.Windows.Forms.Button
    Friend WithEvents btnApply As System.Windows.Forms.Button
    Friend WithEvents btnCancel As System.Windows.Forms.Button
    Friend WithEvents btnOK As System.Windows.Forms.Button

End Class
