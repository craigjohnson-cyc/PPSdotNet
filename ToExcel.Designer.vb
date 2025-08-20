<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()>
Partial Class ToExcel
    Inherits PPSmain.gForm

    'Form overrides dispose to clean up the component list.
    <System.Diagnostics.DebuggerNonUserCode()>
    Protected Overrides Sub Dispose(ByVal disposing As Boolean)
        If disposing AndAlso components IsNot Nothing Then
            components.Dispose()
        End If
        MyBase.Dispose(disposing)
    End Sub

    'Required by the Windows Form Designer
    Private components As System.ComponentModel.IContainer

    'NOTE: The following procedure is required by the Windows Form Designer
    'It can be modified using the Windows Form Designer.  
    'Do not modify it using the code editor.
    <System.Diagnostics.DebuggerStepThrough()>
    Private Sub InitializeComponent()
        Me.g1_Custom = New System.Windows.Forms.Button
        Me.g1_Options = New System.Windows.Forms.Button
        Me.g1_Cancel = New System.Windows.Forms.Button
        Me.g1_OK = New System.Windows.Forms.Button
        Me.g1_Delete = New System.Windows.Forms.Button
        Me.g1_Edit = New System.Windows.Forms.Button
        Me.g1_Insert = New System.Windows.Forms.Button
        Me.DataGrid1 = New System.Windows.Forms.DataGrid
        Me.Label1 = New System.Windows.Forms.Label
        Me.TextBox1 = New System.Windows.Forms.TextBox
        Me.Label2 = New System.Windows.Forms.Label
        Me.TextBox2 = New System.Windows.Forms.TextBox
        Me.Button1 = New System.Windows.Forms.Button
        Me.Label3 = New System.Windows.Forms.Label
        Me.TextBox3 = New System.Windows.Forms.TextBox
        Me.CheckBox1 = New System.Windows.Forms.CheckBox
        CType(Me.DataGrid1, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.SuspendLayout()
        '
        'g1_Custom
        '
        Me.g1_Custom.Location = New System.Drawing.Point(265, 228)
        Me.g1_Custom.Name = "g1_Custom"
        Me.g1_Custom.Size = New System.Drawing.Size(40, 23)
        Me.g1_Custom.TabIndex = 58
        Me.g1_Custom.Text = "Custom"
        Me.g1_Custom.UseVisualStyleBackColor = True
        '
        'g1_Options
        '
        Me.g1_Options.Location = New System.Drawing.Point(226, 228)
        Me.g1_Options.Name = "g1_Options"
        Me.g1_Options.Size = New System.Drawing.Size(40, 23)
        Me.g1_Options.TabIndex = 57
        Me.g1_Options.Text = "Options"
        Me.g1_Options.UseVisualStyleBackColor = True
        '
        'g1_Cancel
        '
        Me.g1_Cancel.Location = New System.Drawing.Point(167, 228)
        Me.g1_Cancel.Name = "g1_Cancel"
        Me.g1_Cancel.Size = New System.Drawing.Size(40, 23)
        Me.g1_Cancel.TabIndex = 60
        Me.g1_Cancel.Text = "Cancel"
        Me.g1_Cancel.UseVisualStyleBackColor = True
        '
        'g1_OK
        '
        Me.g1_OK.Location = New System.Drawing.Point(128, 228)
        Me.g1_OK.Name = "g1_OK"
        Me.g1_OK.Size = New System.Drawing.Size(40, 23)
        Me.g1_OK.TabIndex = 59
        Me.g1_OK.Text = "OK"
        Me.g1_OK.UseVisualStyleBackColor = True
        '
        'g1_Delete
        '
        Me.g1_Delete.Location = New System.Drawing.Point(89, 228)
        Me.g1_Delete.Name = "g1_Delete"
        Me.g1_Delete.Size = New System.Drawing.Size(40, 23)
        Me.g1_Delete.TabIndex = 56
        Me.g1_Delete.Text = "Delete"
        Me.g1_Delete.UseVisualStyleBackColor = True
        '
        'g1_Edit
        '
        Me.g1_Edit.Location = New System.Drawing.Point(50, 228)
        Me.g1_Edit.Name = "g1_Edit"
        Me.g1_Edit.Size = New System.Drawing.Size(40, 23)
        Me.g1_Edit.TabIndex = 55
        Me.g1_Edit.Text = "Edit"
        Me.g1_Edit.UseVisualStyleBackColor = True
        '
        'g1_Insert
        '
        Me.g1_Insert.Location = New System.Drawing.Point(10, 228)
        Me.g1_Insert.Name = "g1_Insert"
        Me.g1_Insert.Size = New System.Drawing.Size(40, 23)
        Me.g1_Insert.TabIndex = 54
        Me.g1_Insert.Text = "Insert"
        Me.g1_Insert.UseVisualStyleBackColor = True
        '
        'DataGrid1
        '
        Me.DataGrid1.BackgroundColor = System.Drawing.SystemColors.Control
        Me.DataGrid1.DataMember = ""
        Me.DataGrid1.HeaderForeColor = System.Drawing.SystemColors.ControlText
        Me.DataGrid1.Location = New System.Drawing.Point(12, 3)
        Me.DataGrid1.Name = "DataGrid1"
        Me.DataGrid1.Size = New System.Drawing.Size(764, 227)
        Me.DataGrid1.TabIndex = 61
        '
        'Label1
        '
        Me.Label1.AutoSize = True
        Me.Label1.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label1.Location = New System.Drawing.Point(9, 262)
        Me.Label1.Name = "Label1"
        Me.Label1.Size = New System.Drawing.Size(35, 13)
        Me.Label1.TabIndex = 62
        Me.Label1.Text = "Query"
        '
        'TextBox1
        '
        Me.TextBox1.Location = New System.Drawing.Point(12, 281)
        Me.TextBox1.Multiline = True
        Me.TextBox1.Name = "TextBox1"
        Me.TextBox1.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.TextBox1.Size = New System.Drawing.Size(764, 141)
        Me.TextBox1.TabIndex = 63
        '
        'Label2
        '
        Me.Label2.AutoSize = True
        Me.Label2.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label2.Location = New System.Drawing.Point(7, 435)
        Me.Label2.Name = "Label2"
        Me.Label2.Size = New System.Drawing.Size(117, 13)
        Me.Label2.TabIndex = 64
        Me.Label2.Text = "Spreadsheet File Name"
        '
        'TextBox2
        '
        Me.TextBox2.Location = New System.Drawing.Point(145, 431)
        Me.TextBox2.Name = "TextBox2"
        Me.TextBox2.Size = New System.Drawing.Size(460, 20)
        Me.TextBox2.TabIndex = 65
        '
        'Button1
        '
        Me.Button1.Location = New System.Drawing.Point(627, 430)
        Me.Button1.Name = "Button1"
        Me.Button1.Size = New System.Drawing.Size(75, 23)
        Me.Button1.TabIndex = 66
        Me.Button1.Text = "Browse"
        Me.Button1.UseVisualStyleBackColor = True
        '
        'Label3
        '
        Me.Label3.AutoSize = True
        Me.Label3.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label3.Location = New System.Drawing.Point(9, 469)
        Me.Label3.Name = "Label3"
        Me.Label3.Size = New System.Drawing.Size(63, 13)
        Me.Label3.TabIndex = 67
        Me.Label3.Text = "Starting Cell"
        '
        'TextBox3
        '
        Me.TextBox3.Location = New System.Drawing.Point(105, 465)
        Me.TextBox3.Name = "TextBox3"
        Me.TextBox3.Size = New System.Drawing.Size(102, 20)
        Me.TextBox3.TabIndex = 68
        '
        'CheckBox1
        '
        Me.CheckBox1.AutoSize = True
        Me.CheckBox1.Location = New System.Drawing.Point(239, 467)
        Me.CheckBox1.Name = "CheckBox1"
        Me.CheckBox1.Size = New System.Drawing.Size(146, 17)
        Me.CheckBox1.TabIndex = 69
        Me.CheckBox1.Text = "Switch rows and columns"
        Me.CheckBox1.UseVisualStyleBackColor = True
        '
        'ToExcel
        '
        Me.ClientSize = New System.Drawing.Size(794, 568)
        Me.Controls.Add(Me.CheckBox1)
        Me.Controls.Add(Me.TextBox3)
        Me.Controls.Add(Me.Label3)
        Me.Controls.Add(Me.Button1)
        Me.Controls.Add(Me.TextBox2)
        Me.Controls.Add(Me.Label2)
        Me.Controls.Add(Me.TextBox1)
        Me.Controls.Add(Me.Label1)
        Me.Controls.Add(Me.g1_Custom)
        Me.Controls.Add(Me.g1_Options)
        Me.Controls.Add(Me.g1_Cancel)
        Me.Controls.Add(Me.g1_OK)
        Me.Controls.Add(Me.g1_Delete)
        Me.Controls.Add(Me.g1_Edit)
        Me.Controls.Add(Me.g1_Insert)
        Me.Controls.Add(Me.DataGrid1)
        Me.Name = "ToExcel"
        Me.Controls.SetChildIndex(Me.btnOK, 0)
        Me.Controls.SetChildIndex(Me.btnCancel, 0)
        Me.Controls.SetChildIndex(Me.btnApply, 0)
        Me.Controls.SetChildIndex(Me.btnSpellChkr, 0)
        Me.Controls.SetChildIndex(Me.DataGrid1, 0)
        Me.Controls.SetChildIndex(Me.g1_Insert, 0)
        Me.Controls.SetChildIndex(Me.g1_Edit, 0)
        Me.Controls.SetChildIndex(Me.g1_Delete, 0)
        Me.Controls.SetChildIndex(Me.g1_OK, 0)
        Me.Controls.SetChildIndex(Me.g1_Cancel, 0)
        Me.Controls.SetChildIndex(Me.g1_Options, 0)
        Me.Controls.SetChildIndex(Me.g1_Custom, 0)
        Me.Controls.SetChildIndex(Me.Label1, 0)
        Me.Controls.SetChildIndex(Me.TextBox1, 0)
        Me.Controls.SetChildIndex(Me.Label2, 0)
        Me.Controls.SetChildIndex(Me.TextBox2, 0)
        Me.Controls.SetChildIndex(Me.Button1, 0)
        Me.Controls.SetChildIndex(Me.Label3, 0)
        Me.Controls.SetChildIndex(Me.TextBox3, 0)
        Me.Controls.SetChildIndex(Me.CheckBox1, 0)
        CType(Me.DataGrid1, System.ComponentModel.ISupportInitialize).EndInit()
        Me.ResumeLayout(False)
        Me.PerformLayout()

    End Sub
    Friend WithEvents g1_Custom As System.Windows.Forms.Button
    Friend WithEvents g1_Options As System.Windows.Forms.Button
    Friend WithEvents g1_Cancel As System.Windows.Forms.Button
    Friend WithEvents g1_OK As System.Windows.Forms.Button
    Friend WithEvents g1_Delete As System.Windows.Forms.Button
    Friend WithEvents g1_Edit As System.Windows.Forms.Button
    Friend WithEvents g1_Insert As System.Windows.Forms.Button
    Friend WithEvents DataGrid1 As System.Windows.Forms.DataGrid
    Friend WithEvents Label1 As System.Windows.Forms.Label
    Friend WithEvents TextBox1 As System.Windows.Forms.TextBox
    Friend WithEvents Label2 As System.Windows.Forms.Label
    Friend WithEvents TextBox2 As System.Windows.Forms.TextBox
    Friend WithEvents Button1 As System.Windows.Forms.Button
    Friend WithEvents Label3 As System.Windows.Forms.Label
    Friend WithEvents TextBox3 As System.Windows.Forms.TextBox
    Friend WithEvents CheckBox1 As System.Windows.Forms.CheckBox

End Class
