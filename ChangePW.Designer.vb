<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class ChangePW
    Inherits PPSmain.gForm


    'Form overrides dispose to clean up the component list.
    Protected Overloads Overrides Sub Dispose(ByVal disposing As Boolean)
        If disposing Then
            If Not (components Is Nothing) Then
                components.Dispose()
            End If
        End If
        MyBase.Dispose(disposing)
    End Sub
    Friend WithEvents Label1 As System.Windows.Forms.Label
    Friend WithEvents Label2 As System.Windows.Forms.Label
    Friend WithEvents Label3 As System.Windows.Forms.Label
    Friend WithEvents HTextBox1 As System.Windows.Forms.TextBox
    Friend WithEvents HTextBox2 As System.Windows.Forms.TextBox
    Friend WithEvents HTextBox3 As System.Windows.Forms.TextBox
    Friend WithEvents ComboBox1 As System.Windows.Forms.ComboBox

    'Required by the Windows Form Designer
    Private components As System.ComponentModel.IContainer

    'NOTE: The following procedure is required by the Windows Form Designer
    'It can be modified using the Windows Form Designer.  
    'Do not modify it using the code editor.
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()
        Dim resources As System.ComponentModel.ComponentResourceManager = New System.ComponentModel.ComponentResourceManager(GetType(ChangePW))
        'Me.btnOK = New System.Windows.Forms.Button
        'Me.btnCancel = New System.Windows.Forms.Button
        Me.Label1 = New System.Windows.Forms.Label
        Me.Label2 = New System.Windows.Forms.Label
        Me.Label3 = New System.Windows.Forms.Label
        Me.HTextBox1 = New HTextBox
        Me.HTextBox2 = New HTextBox
        Me.HTextBox3 = New HTextBox
        Me.ComboBox1 = New System.Windows.Forms.ComboBox
        Me.SuspendLayout()
        '
        'btnOK
        '
        'Me.btnOK.Location = New System.Drawing.Point(442, 189)
        'Me.btnOK.Name = "btnOK"
        'Me.btnOK.Size = New System.Drawing.Size(99, 25)
        'Me.btnOK.TabIndex = 5
        'Me.btnOK.Text = "OK"
        '
        'btnCancel
        '
        'Me.btnCancel.DialogResult = System.Windows.Forms.DialogResult.Cancel
        'Me.btnCancel.Location = New System.Drawing.Point(546, 189)
        'Me.btnCancel.Name = "btnCancel"
        'Me.btnCancel.Size = New System.Drawing.Size(99, 25)
        'Me.btnCancel.TabIndex = 6
        'Me.btnCancel.Text = "Cancel"
        '
        'Label1
        '
        Me.Label1.AutoSize = True
        Me.Label1.Font = New System.Drawing.Font("Microsoft Sans Serif", 14.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label1.Location = New System.Drawing.Point(21, 29)
        Me.Label1.Name = "Label1"
        Me.Label1.Size = New System.Drawing.Size(105, 24)
        Me.Label1.TabIndex = 2
        Me.Label1.Text = "User Name:"
        Me.Label1.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label2
        '
        Me.Label2.AutoSize = True
        Me.Label2.Font = New System.Drawing.Font("Microsoft Sans Serif", 14.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label2.Location = New System.Drawing.Point(21, 80)
        Me.Label2.Name = "Label2"
        Me.Label2.Size = New System.Drawing.Size(136, 24)
        Me.Label2.TabIndex = 3
        Me.Label2.Text = "New Password:"
        Me.Label2.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label3
        '
        Me.Label3.AutoSize = True
        Me.Label3.Font = New System.Drawing.Font("Microsoft Sans Serif", 14.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label3.Location = New System.Drawing.Point(21, 134)
        Me.Label3.Name = "Label3"
        Me.Label3.Size = New System.Drawing.Size(200, 24)
        Me.Label3.TabIndex = 4
        Me.Label3.Text = "Retype New Password:"
        Me.Label3.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'HTextBox1
        '
        Me.HTextBox1.Font = New System.Drawing.Font("Microsoft Sans Serif", 14.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.HTextBox1.Location = New System.Drawing.Point(238, 27)
        Me.HTextBox1.Name = "HTextBox1"
        Me.HTextBox1.PasswordChar = Global.Microsoft.VisualBasic.ChrW(42)
        Me.HTextBox1.Size = New System.Drawing.Size(407, 29)
        Me.HTextBox1.TabIndex = 1
        '
        'HTextBox2
        '
        Me.HTextBox2.Font = New System.Drawing.Font("Microsoft Sans Serif", 14.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.HTextBox2.Location = New System.Drawing.Point(238, 78)
        Me.HTextBox2.Name = "HTextBox2"
        Me.HTextBox2.PasswordChar = Global.Microsoft.VisualBasic.ChrW(42)
        Me.HTextBox2.Size = New System.Drawing.Size(407, 29)
        Me.HTextBox2.TabIndex = 3
        '
        'HTextBox3
        '
        Me.HTextBox3.Font = New System.Drawing.Font("Microsoft Sans Serif", 14.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.HTextBox3.Location = New System.Drawing.Point(238, 132)
        Me.HTextBox3.Name = "HTextBox3"
        Me.HTextBox3.PasswordChar = Global.Microsoft.VisualBasic.ChrW(42)
        Me.HTextBox3.Size = New System.Drawing.Size(407, 29)
        Me.HTextBox3.TabIndex = 4
        '
        'ComboBox1
        '
        Me.ComboBox1.Font = New System.Drawing.Font("Microsoft Sans Serif", 14.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.ComboBox1.FormattingEnabled = True
        Me.ComboBox1.Location = New System.Drawing.Point(238, 27)
        Me.ComboBox1.Name = "ComboBox1"
        Me.ComboBox1.Size = New System.Drawing.Size(407, 32)
        Me.ComboBox1.TabIndex = 2
        '
        'ChangePW
        '
        Me.AutoScaleBaseSize = New System.Drawing.Size(5, 13)
        Me.ClientSize = New System.Drawing.Size(657, 227)
        Me.Controls.Add(Me.ComboBox1)
        Me.Controls.Add(Me.HTextBox3)
        Me.Controls.Add(Me.HTextBox2)
        Me.Controls.Add(Me.HTextBox1)
        Me.Controls.Add(Me.Label3)
        Me.Controls.Add(Me.Label2)
        Me.Controls.Add(Me.Label1)
        'Me.Controls.Add(Me.btnCancel)
        'Me.Controls.Add(Me.btnOK)
        Me.Icon = CType(resources.GetObject("$this.Icon"), System.Drawing.Icon)
        Me.Name = "ChangePW"
        Me.ShowInTaskbar = False
        Me.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen
        Me.Text = "Change Your Password"
        Me.ResumeLayout(False)
        Me.PerformLayout()

    End Sub

    Public Sub New()

        ' This call is required by the Windows Form Designer.
        InitializeComponent()

        ' Add any initialization after the InitializeComponent() call.
        'cusBehaviorChangePW = New cusBehaviorChangePW

    End Sub
End Class
