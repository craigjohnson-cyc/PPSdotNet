<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class cntTransferResp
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
        Me.FormCancel = New System.Windows.Forms.Button
        Me.FormOK = New System.Windows.Forms.Button
        Me.Label1 = New System.Windows.Forms.Label
        Me.ListBox1 = New System.Windows.Forms.ListBox
        Me.SuspendLayout()
        '
        'FormCancel
        '
        Me.FormCancel.Location = New System.Drawing.Point(351, 264)
        Me.FormCancel.Name = "FormCancel"
        Me.FormCancel.Size = New System.Drawing.Size(72, 24)
        Me.FormCancel.TabIndex = 7
        Me.FormCancel.Text = "Cancel"
        '
        'FormOK
        '
        Me.FormOK.Location = New System.Drawing.Point(279, 264)
        Me.FormOK.Name = "FormOK"
        Me.FormOK.Size = New System.Drawing.Size(72, 24)
        Me.FormOK.TabIndex = 6
        Me.FormOK.Text = "OK"
        '
        'Label1
        '
        Me.Label1.Location = New System.Drawing.Point(18, 177)
        Me.Label1.Name = "Label1"
        Me.Label1.Size = New System.Drawing.Size(400, 64)
        Me.Label1.TabIndex = 5
        Me.Label1.Text = "Highlight the name of the person you want to transfer responsiblities to, then cl" & _
            "ick OK.  Click Cancel to quit without choosing a staff member."
        '
        'ListBox1
        '
        Me.ListBox1.FormattingEnabled = True
        Me.ListBox1.Location = New System.Drawing.Point(66, 25)
        Me.ListBox1.Name = "ListBox1"
        Me.ListBox1.Size = New System.Drawing.Size(312, 134)
        Me.ListBox1.TabIndex = 4
        '
        'cntTransferResp
        '
        Me.AutoScaleDimensions = New System.Drawing.SizeF(6.0!, 13.0!)
        Me.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font
        Me.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D
        Me.Controls.Add(Me.FormCancel)
        Me.Controls.Add(Me.FormOK)
        Me.Controls.Add(Me.Label1)
        Me.Controls.Add(Me.ListBox1)
        Me.Name = "cntTransferResp"
        Me.Size = New System.Drawing.Size(440, 312)
        Me.ResumeLayout(False)

    End Sub
    Friend WithEvents FormCancel As System.Windows.Forms.Button
    Friend WithEvents FormOK As System.Windows.Forms.Button
    Friend WithEvents Label1 As System.Windows.Forms.Label
    Friend WithEvents ListBox1 As System.Windows.Forms.ListBox

End Class
