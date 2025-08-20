<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class cntServObjSign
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
        Me.Text1 = New PPSmain.HTextBox
        Me.Label2 = New System.Windows.Forms.Label
        Me.Label1 = New System.Windows.Forms.Label
        Me.Command2 = New System.Windows.Forms.Button
        Me.Command1 = New System.Windows.Forms.Button
        Me.SuspendLayout()
        '
        'Text1
        '
        Me.Text1.Location = New System.Drawing.Point(254, 176)
        Me.Text1.Name = "Text1"
        Me.Text1.Size = New System.Drawing.Size(296, 20)
        Me.Text1.TabIndex = 9
        Me.Text1.Text = "Text1"
        '
        'Label2
        '
        Me.Label2.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label2.Location = New System.Drawing.Point(254, 136)
        Me.Label2.Name = "Label2"
        Me.Label2.Size = New System.Drawing.Size(296, 24)
        Me.Label2.TabIndex = 8
        Me.Label2.Text = "Enter PPSQL Password"
        '
        'Label1
        '
        Me.Label1.Location = New System.Drawing.Point(254, 40)
        Me.Label1.Name = "Label1"
        Me.Label1.Size = New System.Drawing.Size(296, 80)
        Me.Label1.TabIndex = 7
        Me.Label1.Text = "Label1"
        '
        'Command2
        '
        Me.Command2.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Command2.Location = New System.Drawing.Point(14, 88)
        Me.Command2.Name = "Command2"
        Me.Command2.Size = New System.Drawing.Size(208, 24)
        Me.Command2.TabIndex = 6
        Me.Command2.Text = "Save and Sign Service Objective"
        '
        'Command1
        '
        Me.Command1.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Command1.Location = New System.Drawing.Point(14, 40)
        Me.Command1.Name = "Command1"
        Me.Command1.Size = New System.Drawing.Size(208, 24)
        Me.Command1.TabIndex = 5
        Me.Command1.Text = "Save Without Signing"
        '
        'cntServObjSign
        '
        Me.AutoScaleDimensions = New System.Drawing.SizeF(6.0!, 13.0!)
        Me.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font
        Me.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D
        Me.Controls.Add(Me.Text1)
        Me.Controls.Add(Me.Label2)
        Me.Controls.Add(Me.Label1)
        Me.Controls.Add(Me.Command2)
        Me.Controls.Add(Me.Command1)
        Me.Name = "cntServObjSign"
        Me.Size = New System.Drawing.Size(564, 236)
        Me.ResumeLayout(False)
        Me.PerformLayout()

    End Sub
    Friend WithEvents Text1 As PPSmain.HTextBox
    Friend WithEvents Label2 As System.Windows.Forms.Label
    Friend WithEvents Label1 As System.Windows.Forms.Label
    Friend WithEvents Command2 As System.Windows.Forms.Button
    Friend WithEvents Command1 As System.Windows.Forms.Button

End Class
