<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class ServObjSign
    Inherits System.Windows.Forms.Form


    Public Sub New()
        MyBase.New()

        'This call is required by the Windows Form Designer.
        InitializeComponent()

        'Add any initialization after the InitializeComponent() call
        cusBehaviorServObjSign = New cusBehaviorServObjSign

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

    'Required by the Windows Form Designer
    Private components As System.ComponentModel.IContainer

    'NOTE: The following procedure is required by the Windows Form Designer
    'It can be modified using the Windows Form Designer.  
    'Do not modify it using the code editor.
    Friend WithEvents Command1 As System.Windows.Forms.Button
    Friend WithEvents Command2 As System.Windows.Forms.Button
    Friend WithEvents Label1 As System.Windows.Forms.Label
    Friend WithEvents Label2 As System.Windows.Forms.Label
    Friend WithEvents Text1 As HTextBox
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()
        Dim resources As System.ComponentModel.ComponentResourceManager = New System.ComponentModel.ComponentResourceManager(GetType(ServObjSign))
        Me.Command1 = New System.Windows.Forms.Button
        Me.Command2 = New System.Windows.Forms.Button
        Me.Label1 = New System.Windows.Forms.Label
        Me.Label2 = New System.Windows.Forms.Label
        Me.Text1 = New HTextBox
        Me.SuspendLayout()
        '
        'Command1
        '
        Me.Command1.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Command1.Location = New System.Drawing.Point(8, 16)
        Me.Command1.Name = "Command1"
        Me.Command1.Size = New System.Drawing.Size(208, 24)
        Me.Command1.TabIndex = 0
        Me.Command1.Text = "Save Without Signing"
        '
        'Command2
        '
        Me.Command2.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Command2.Location = New System.Drawing.Point(8, 64)
        Me.Command2.Name = "Command2"
        Me.Command2.Size = New System.Drawing.Size(208, 24)
        Me.Command2.TabIndex = 1
        Me.Command2.Text = "Save and Sign Service Objective"
        '
        'Label1
        '
        Me.Label1.Location = New System.Drawing.Point(248, 16)
        Me.Label1.Name = "Label1"
        Me.Label1.Size = New System.Drawing.Size(296, 80)
        Me.Label1.TabIndex = 2
        Me.Label1.Text = "Label1"
        '
        'Label2
        '
        Me.Label2.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label2.Location = New System.Drawing.Point(248, 112)
        Me.Label2.Name = "Label2"
        Me.Label2.Size = New System.Drawing.Size(296, 24)
        Me.Label2.TabIndex = 3
        Me.Label2.Text = "Enter PPSQL Password"
        '
        'Text1
        '
        Me.Text1.Location = New System.Drawing.Point(248, 152)
        Me.Text1.Name = "Text1"
        Me.Text1.Size = New System.Drawing.Size(296, 20)
        Me.Text1.TabIndex = 4
        Me.Text1.Text = "Text1"
        '
        'ServObjSign
        '
        Me.AutoScaleBaseSize = New System.Drawing.Size(5, 13)
        Me.ClientSize = New System.Drawing.Size(560, 206)
        Me.Controls.Add(Me.Text1)
        Me.Controls.Add(Me.Label2)
        Me.Controls.Add(Me.Label1)
        Me.Controls.Add(Me.Command2)
        Me.Controls.Add(Me.Command1)
        Me.Icon = CType(resources.GetObject("$this.Icon"), System.Drawing.Icon)
        Me.Name = "ServObjSign"
        Me.ShowInTaskbar = False
        Me.Text = "ServObjSign"
        Me.ResumeLayout(False)
        Me.PerformLayout()

    End Sub

End Class
