<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class findcli
    Inherits PPSmain.gForm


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
    Friend WithEvents CheckBox1 As System.Windows.Forms.CheckBox
    Friend WithEvents PictureBox1 As System.Windows.Forms.PictureBox
    Friend WithEvents Label1 As System.Windows.Forms.Label
    Friend WithEvents Label2 As System.Windows.Forms.Label
    Friend WithEvents FormOk As System.Windows.Forms.Button
    Friend WithEvents FormApply As System.Windows.Forms.Button
    Friend WithEvents FormOpen As System.Windows.Forms.Button
    Friend WithEvents FormCancel As System.Windows.Forms.Button
    Public WithEvents DataGrid1 As System.Windows.Forms.DataGrid
    Friend WithEvents gDelete As System.Windows.Forms.Button
    Friend WithEvents gEdit As System.Windows.Forms.Button
    Friend WithEvents gInsert As System.Windows.Forms.Button
    Friend WithEvents gOptions As System.Windows.Forms.Button
    Friend WithEvents gCustom As System.Windows.Forms.Button
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()
        Me.CheckBox1 = New System.Windows.Forms.CheckBox
        Me.PictureBox1 = New System.Windows.Forms.PictureBox
        Me.Label1 = New System.Windows.Forms.Label
        Me.Label2 = New System.Windows.Forms.Label
        Me.FormOk = New System.Windows.Forms.Button
        Me.FormApply = New System.Windows.Forms.Button
        Me.FormOpen = New System.Windows.Forms.Button
        Me.FormCancel = New System.Windows.Forms.Button
        Me.DataGrid1 = New System.Windows.Forms.DataGrid
        Me.gDelete = New System.Windows.Forms.Button
        Me.gEdit = New System.Windows.Forms.Button
        Me.gInsert = New System.Windows.Forms.Button
        Me.gOptions = New System.Windows.Forms.Button
        Me.gCustom = New System.Windows.Forms.Button
        CType(Me.PictureBox1, System.ComponentModel.ISupportInitialize).BeginInit()
        CType(Me.DataGrid1, System.ComponentModel.ISupportInitialize).BeginInit()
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
        'DataGrid1
        '
        Me.DataGrid1.BackgroundColor = System.Drawing.SystemColors.Control
        Me.DataGrid1.DataMember = ""
        Me.DataGrid1.HeaderForeColor = System.Drawing.SystemColors.ControlText
        Me.DataGrid1.Location = New System.Drawing.Point(9, 24)
        Me.DataGrid1.Name = "DataGrid1"
        Me.DataGrid1.Size = New System.Drawing.Size(270, 464)
        Me.DataGrid1.TabIndex = 9
        '
        'gDelete
        '
        Me.gDelete.Location = New System.Drawing.Point(98, 488)
        Me.gDelete.Name = "gDelete"
        Me.gDelete.Size = New System.Drawing.Size(45, 24)
        Me.gDelete.TabIndex = 17
        Me.gDelete.Text = "Delete"
        '
        'gEdit
        '
        Me.gEdit.Location = New System.Drawing.Point(54, 488)
        Me.gEdit.Name = "gEdit"
        Me.gEdit.Size = New System.Drawing.Size(44, 24)
        Me.gEdit.TabIndex = 16
        Me.gEdit.Text = "Edit"
        '
        'gInsert
        '
        Me.gInsert.Location = New System.Drawing.Point(9, 488)
        Me.gInsert.Name = "gInsert"
        Me.gInsert.Size = New System.Drawing.Size(44, 24)
        Me.gInsert.TabIndex = 15
        Me.gInsert.Text = "Insert"
        '
        'gOptions
        '
        Me.gOptions.Location = New System.Drawing.Point(144, 488)
        Me.gOptions.Name = "gOptions"
        Me.gOptions.Size = New System.Drawing.Size(45, 24)
        Me.gOptions.TabIndex = 18
        Me.gOptions.Text = "Options"
        '
        'gCustom
        '
        Me.gCustom.Location = New System.Drawing.Point(190, 488)
        Me.gCustom.Name = "gCustom"
        Me.gCustom.Size = New System.Drawing.Size(45, 24)
        Me.gCustom.TabIndex = 19
        Me.gCustom.Text = "Custom"
        '
        'findcli
        '
        Me.AutoScaleBaseSize = New System.Drawing.Size(5, 13)
        Me.ClientSize = New System.Drawing.Size(794, 568)
        Me.Controls.Add(Me.gCustom)
        Me.Controls.Add(Me.gOptions)
        Me.Controls.Add(Me.gDelete)
        Me.Controls.Add(Me.gEdit)
        Me.Controls.Add(Me.gInsert)
        Me.Controls.Add(Me.CheckBox1)
        Me.Controls.Add(Me.DataGrid1)
        Me.Controls.Add(Me.PictureBox1)
        Me.Controls.Add(Me.Label1)
        Me.Controls.Add(Me.Label2)
        Me.Name = "findcli"
        Me.Text = "Select a folder to open"
        Me.Controls.SetChildIndex(Me.btnSpellChkr, 0)
        Me.Controls.SetChildIndex(Me.Label2, 0)
        Me.Controls.SetChildIndex(Me.Label1, 0)
        Me.Controls.SetChildIndex(Me.PictureBox1, 0)
        Me.Controls.SetChildIndex(Me.DataGrid1, 0)
        Me.Controls.SetChildIndex(Me.CheckBox1, 0)
        Me.Controls.SetChildIndex(Me.gInsert, 0)
        Me.Controls.SetChildIndex(Me.gEdit, 0)
        Me.Controls.SetChildIndex(Me.gDelete, 0)
        Me.Controls.SetChildIndex(Me.gOptions, 0)
        Me.Controls.SetChildIndex(Me.gCustom, 0)
        Me.Controls.SetChildIndex(Me.btnApply, 0)
        Me.Controls.SetChildIndex(Me.btnCancel, 0)
        Me.Controls.SetChildIndex(Me.btnOK, 0)
        CType(Me.PictureBox1, System.ComponentModel.ISupportInitialize).EndInit()
        CType(Me.DataGrid1, System.ComponentModel.ISupportInitialize).EndInit()
        Me.ResumeLayout(False)

    End Sub


End Class
