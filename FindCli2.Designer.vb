<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class FindCli2
    Inherits PPSmain.gForm


    Public Sub New()
        MyBase.New()

        'This call is required by the Windows Form Designer.
        InitializeComponent()
        'cusBehaviorFindCli = New cusBehaviorFindCli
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
    Friend WithEvents CheckBox1 As System.Windows.Forms.CheckBox
    Friend WithEvents PictureBox1 As System.Windows.Forms.PictureBox
    Friend WithEvents Label1 As System.Windows.Forms.Label
    Friend WithEvents Label2 As System.Windows.Forms.Label
    Friend WithEvents FormOk As System.Windows.Forms.Button
    Friend WithEvents FormApply As System.Windows.Forms.Button
    Friend WithEvents FormOpen As System.Windows.Forms.Button
    Friend WithEvents FormCancel As System.Windows.Forms.Button
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()
        Me.CheckBox1 = New System.Windows.Forms.CheckBox
        Me.PictureBox1 = New System.Windows.Forms.PictureBox
        Me.Label1 = New System.Windows.Forms.Label
        Me.Label2 = New System.Windows.Forms.Label
        Me.FormOk = New System.Windows.Forms.Button
        Me.FormApply = New System.Windows.Forms.Button
        Me.FormOpen = New System.Windows.Forms.Button
        Me.FormCancel = New System.Windows.Forms.Button
        Me.GSel1 = New PPSmain.GSel
        CType(Me.PictureBox1, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.SuspendLayout()
        '
        'CheckBox1
        '
        Me.CheckBox1.Location = New System.Drawing.Point(12, 520)
        Me.CheckBox1.Name = "CheckBox1"
        Me.CheckBox1.Size = New System.Drawing.Size(216, 24)
        Me.CheckBox1.TabIndex = 0
        Me.CheckBox1.Text = "Include discharged people?"
        '
        'PictureBox1
        '
        Me.PictureBox1.Location = New System.Drawing.Point(299, 24)
        Me.PictureBox1.Name = "PictureBox1"
        Me.PictureBox1.Size = New System.Drawing.Size(464, 368)
        Me.PictureBox1.SizeMode = System.Windows.Forms.PictureBoxSizeMode.StretchImage
        Me.PictureBox1.TabIndex = 2
        Me.PictureBox1.TabStop = False
        '
        'Label1
        '
        Me.Label1.Location = New System.Drawing.Point(297, 408)
        Me.Label1.Name = "Label1"
        Me.Label1.Size = New System.Drawing.Size(466, 49)
        Me.Label1.TabIndex = 3
        Me.Label1.Text = "Label1"
        '
        'Label2
        '
        Me.Label2.Location = New System.Drawing.Point(302, 464)
        Me.Label2.Name = "Label2"
        Me.Label2.Size = New System.Drawing.Size(461, 49)
        Me.Label2.TabIndex = 4
        Me.Label2.Text = "Label2"
        '
        'FormOk
        '
        Me.FormOk.Location = New System.Drawing.Point(0, 0)
        Me.FormOk.Name = "FormOk"
        Me.FormOk.Size = New System.Drawing.Size(75, 23)
        Me.FormOk.TabIndex = 0
        '
        'FormApply
        '
        Me.FormApply.Location = New System.Drawing.Point(0, 0)
        Me.FormApply.Name = "FormApply"
        Me.FormApply.Size = New System.Drawing.Size(75, 23)
        Me.FormApply.TabIndex = 0
        '
        'FormOpen
        '
        Me.FormOpen.Location = New System.Drawing.Point(0, 0)
        Me.FormOpen.Name = "FormOpen"
        Me.FormOpen.Size = New System.Drawing.Size(75, 23)
        Me.FormOpen.TabIndex = 0
        '
        'FormCancel
        '
        Me.FormCancel.Location = New System.Drawing.Point(0, 0)
        Me.FormCancel.Name = "FormCancel"
        Me.FormCancel.Size = New System.Drawing.Size(75, 23)
        Me.FormCancel.TabIndex = 0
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
        Me.GSel1.Location = New System.Drawing.Point(12, 24)
        Me.GSel1.MinimumSize = New System.Drawing.Size(261, 110)
        Me.GSel1.Name = "GSel1"
        Me.GSel1.Size = New System.Drawing.Size(263, 489)
        Me.GSel1.TabIndex = 5
        '
        'FindCli2
        '
        Me.AutoScaleBaseSize = New System.Drawing.Size(5, 13)
        Me.ClientSize = New System.Drawing.Size(794, 568)
        Me.Controls.Add(Me.CheckBox1)
        Me.Controls.Add(Me.PictureBox1)
        Me.Controls.Add(Me.Label1)
        Me.Controls.Add(Me.GSel1)
        Me.Controls.Add(Me.Label2)
        Me.MinimumSize = New System.Drawing.Size(800, 600)
        Me.Name = "FindCli2"
        Me.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent
        Me.Text = "The Personal Planning System - Select a folder to open"
        Me.Controls.SetChildIndex(Me.btnSpellChkr, 0)
        Me.Controls.SetChildIndex(Me.Label2, 0)
        Me.Controls.SetChildIndex(Me.GSel1, 0)
        Me.Controls.SetChildIndex(Me.Label1, 0)
        Me.Controls.SetChildIndex(Me.PictureBox1, 0)
        Me.Controls.SetChildIndex(Me.CheckBox1, 0)
        Me.Controls.SetChildIndex(Me.btnApply, 0)
        Me.Controls.SetChildIndex(Me.btnCancel, 0)
        Me.Controls.SetChildIndex(Me.btnOK, 0)
        CType(Me.PictureBox1, System.ComponentModel.ISupportInitialize).EndInit()
        Me.ResumeLayout(False)

    End Sub
    Friend WithEvents GSel1 As PPSmain.GSel


End Class
