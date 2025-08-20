<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class SQLCommand
    Inherits PPSmain.gForm


    Public Sub New()
        MyBase.New()

        'This call is required by the Windows Form Designer.
        InitializeComponent()

        'Add any initialization after the InitializeComponent() call
        'cusBehaviorSQLCommand = New cusBehaviorSQLCommand

    End Sub
    Friend WithEvents Label1 As System.Windows.Forms.Label
    Friend WithEvents Edit1 As System.Windows.Forms.TextBox
    Friend WithEvents DataGrid1 As System.Windows.Forms.DataGrid
    Friend WithEvents Text1 As System.Windows.Forms.TextBox
    Friend WithEvents Command3 As System.Windows.Forms.Button
    Friend WithEvents Command2 As System.Windows.Forms.Button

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
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()
        Dim resources As System.ComponentModel.ComponentResourceManager = New System.ComponentModel.ComponentResourceManager(GetType(SQLCommand))
        Me.Label1 = New System.Windows.Forms.Label
        Me.Edit1 = New System.Windows.Forms.TextBox
        Me.DataGrid1 = New System.Windows.Forms.DataGrid
        Me.Text1 = New System.Windows.Forms.TextBox
        Me.Command3 = New System.Windows.Forms.Button
        Me.Command2 = New System.Windows.Forms.Button
        CType(Me.DataGrid1, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.SuspendLayout()
        '
        'Label1
        '
        Me.Label1.AutoSize = True
        Me.Label1.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label1.Location = New System.Drawing.Point(10, 10)
        Me.Label1.Name = "Label1"
        Me.Label1.Size = New System.Drawing.Size(117, 13)
        Me.Label1.TabIndex = 4
        Me.Label1.Text = "Enter an SQL Command"
        '
        'Edit1
        '
        Me.Edit1.AcceptsReturn = True
        Me.Edit1.AcceptsTab = True
        Me.Edit1.Location = New System.Drawing.Point(10, 34)
        Me.Edit1.Multiline = True
        Me.Edit1.Name = "Edit1"
        Me.Edit1.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.Edit1.Size = New System.Drawing.Size(766, 162)
        Me.Edit1.TabIndex = 5
        '
        'DataGrid1
        '
        Me.DataGrid1.AllowSorting = False
        Me.DataGrid1.BackgroundColor = System.Drawing.SystemColors.Control
        Me.DataGrid1.DataMember = ""
        Me.DataGrid1.HeaderForeColor = System.Drawing.SystemColors.ControlText
        Me.DataGrid1.Location = New System.Drawing.Point(10, 207)
        Me.DataGrid1.Name = "DataGrid1"
        Me.DataGrid1.Size = New System.Drawing.Size(766, 314)
        Me.DataGrid1.TabIndex = 6
        Me.DataGrid1.Visible = False
        '
        'Text1
        '
        Me.Text1.Location = New System.Drawing.Point(10, 541)
        Me.Text1.Name = "Text1"
        Me.Text1.Size = New System.Drawing.Size(181, 20)
        Me.Text1.TabIndex = 7
        '
        'Command3
        '
        Me.Command3.Location = New System.Drawing.Point(197, 541)
        Me.Command3.Name = "Command3"
        Me.Command3.Size = New System.Drawing.Size(61, 23)
        Me.Command3.TabIndex = 8
        Me.Command3.Text = "Binary"
        '
        'Command2
        '
        Me.Command2.Location = New System.Drawing.Point(264, 541)
        Me.Command2.Name = "Command2"
        Me.Command2.Size = New System.Drawing.Size(75, 23)
        Me.Command2.TabIndex = 9
        Me.Command2.Text = "Write Code"
        '
        'SQLCommand
        '
        Me.AutoScaleBaseSize = New System.Drawing.Size(5, 13)
        Me.ClientSize = New System.Drawing.Size(792, 566)
        Me.Controls.Add(Me.Command2)
        Me.Controls.Add(Me.Command3)
        Me.Controls.Add(Me.Text1)
        Me.Controls.Add(Me.DataGrid1)
        Me.Controls.Add(Me.Edit1)
        Me.Controls.Add(Me.Label1)
        Me.Icon = CType(resources.GetObject("$this.Icon"), System.Drawing.Icon)
        Me.Name = "SQLCommand"
        Me.Text = "Form1"
        Me.Controls.SetChildIndex(Me.Label1, 0)
        Me.Controls.SetChildIndex(Me.Edit1, 0)
        Me.Controls.SetChildIndex(Me.btnOK, 0)
        Me.Controls.SetChildIndex(Me.btnCancel, 0)
        Me.Controls.SetChildIndex(Me.btnApply, 0)
        Me.Controls.SetChildIndex(Me.btnSpellChkr, 0)
        Me.Controls.SetChildIndex(Me.DataGrid1, 0)
        Me.Controls.SetChildIndex(Me.Text1, 0)
        Me.Controls.SetChildIndex(Me.Command3, 0)
        Me.Controls.SetChildIndex(Me.Command2, 0)
        CType(Me.DataGrid1, System.ComponentModel.ISupportInitialize).EndInit()
        Me.ResumeLayout(False)
        Me.PerformLayout()

    End Sub


End Class
