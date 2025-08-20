<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class TransferResp
    Inherits System.Windows.Forms.Form


    Public Sub New()
        MyBase.New()

        'This call is required by the Windows Form Designer.
        InitializeComponent()

        'Add any initialization after the InitializeComponent() call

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
    Friend WithEvents ListBox1 As System.Windows.Forms.ListBox
    Friend WithEvents Label1 As System.Windows.Forms.Label
    Friend WithEvents FormOK As System.Windows.Forms.Button
    Friend WithEvents FormCancel As System.Windows.Forms.Button
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()
        Dim resources As System.ComponentModel.ComponentResourceManager = New System.ComponentModel.ComponentResourceManager(GetType(TransferResp))
        Me.ListBox1 = New System.Windows.Forms.ListBox
        Me.Label1 = New System.Windows.Forms.Label
        Me.FormOK = New System.Windows.Forms.Button
        Me.FormCancel = New System.Windows.Forms.Button
        Me.SuspendLayout()
        '
        'ListBox1
        '
        Me.ListBox1.FormattingEnabled = True
        Me.ListBox1.Location = New System.Drawing.Point(64, 8)
        Me.ListBox1.Name = "ListBox1"
        Me.ListBox1.Size = New System.Drawing.Size(312, 134)
        Me.ListBox1.TabIndex = 0
        '
        'Label1
        '
        Me.Label1.Location = New System.Drawing.Point(16, 160)
        Me.Label1.Name = "Label1"
        Me.Label1.Size = New System.Drawing.Size(400, 64)
        Me.Label1.TabIndex = 1
        Me.Label1.Text = "Highlight the name of the person you want to transfer responsiblities to, then cl" & _
            "ick OK.  Click Cancel to quit without choosing a staff member."
        '
        'FormOK
        '
        Me.FormOK.Location = New System.Drawing.Point(277, 247)
        Me.FormOK.Name = "FormOK"
        Me.FormOK.Size = New System.Drawing.Size(72, 24)
        Me.FormOK.TabIndex = 2
        Me.FormOK.Text = "OK"
        '
        'FormCancel
        '
        Me.FormCancel.Location = New System.Drawing.Point(349, 247)
        Me.FormCancel.Name = "FormCancel"
        Me.FormCancel.Size = New System.Drawing.Size(72, 24)
        Me.FormCancel.TabIndex = 3
        Me.FormCancel.Text = "Cancel"
        '
        'transferresp
        '
        Me.AutoScaleBaseSize = New System.Drawing.Size(5, 13)
        Me.ClientSize = New System.Drawing.Size(432, 278)
        Me.Controls.Add(Me.FormCancel)
        Me.Controls.Add(Me.FormOK)
        Me.Controls.Add(Me.Label1)
        Me.Controls.Add(Me.ListBox1)
        Me.Icon = CType(resources.GetObject("$this.Icon"), System.Drawing.Icon)
        Me.Name = "transferresp"
        Me.ShowInTaskbar = False
        Me.Text = "The Personal Planning System"
        Me.ResumeLayout(False)

    End Sub

End Class
