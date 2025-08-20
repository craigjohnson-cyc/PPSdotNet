<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class cntAssessor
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
        Me.TabControl1 = New System.Windows.Forms.TabControl
        Me.TabPage1 = New System.Windows.Forms.TabPage
        Me.TabPage2 = New System.Windows.Forms.TabPage
        Me.TabPage3 = New System.Windows.Forms.TabPage
        Me.TabPage4 = New System.Windows.Forms.TabPage
        Me.Panel1 = New System.Windows.Forms.Panel
        Me.HTextBox1 = New PPSmain.HTextBox
        Me.g1_Custom = New System.Windows.Forms.Button
        Me.g1_Options = New System.Windows.Forms.Button
        Me.g1_Cancel = New System.Windows.Forms.Button
        Me.g1_OK = New System.Windows.Forms.Button
        Me.g1_Delete = New System.Windows.Forms.Button
        Me.g1_Edit = New System.Windows.Forms.Button
        Me.g1_Insert = New System.Windows.Forms.Button
        Me.DataGrid1 = New System.Windows.Forms.DataGrid
        Me.HTextBox3 = New PPSmain.HTextBox
        Me.g2_Custom = New System.Windows.Forms.Button
        Me.g2_Options = New System.Windows.Forms.Button
        Me.g2_Cancel = New System.Windows.Forms.Button
        Me.g2_OK = New System.Windows.Forms.Button
        Me.g2_Delete = New System.Windows.Forms.Button
        Me.g2_Edit = New System.Windows.Forms.Button
        Me.g2_Insert = New System.Windows.Forms.Button
        Me.DataGrid2 = New System.Windows.Forms.DataGrid
        Me.ComboBox2 = New System.Windows.Forms.ComboBox
        Me.Label4 = New System.Windows.Forms.Label
        Me.ComboBox1 = New System.Windows.Forms.ComboBox
        Me.Label3 = New System.Windows.Forms.Label
        Me.Label2 = New System.Windows.Forms.Label
        Me.Label1 = New System.Windows.Forms.Label
        Me.HTextBox5 = New PPSmain.HTextBox
        Me.HTextBox4 = New PPSmain.HTextBox
        Me.g3_Custom = New System.Windows.Forms.Button
        Me.g3_Options = New System.Windows.Forms.Button
        Me.g3_Cancel = New System.Windows.Forms.Button
        Me.g3_OK = New System.Windows.Forms.Button
        Me.g3_Delete = New System.Windows.Forms.Button
        Me.g3_Edit = New System.Windows.Forms.Button
        Me.g3_Insert = New System.Windows.Forms.Button
        Me.DataGrid3 = New System.Windows.Forms.DataGrid
        Me.TabControl1.SuspendLayout()
        Me.TabPage1.SuspendLayout()
        Me.TabPage2.SuspendLayout()
        Me.TabPage3.SuspendLayout()
        Me.TabPage4.SuspendLayout()
        CType(Me.DataGrid1, System.ComponentModel.ISupportInitialize).BeginInit()
        CType(Me.DataGrid2, System.ComponentModel.ISupportInitialize).BeginInit()
        CType(Me.DataGrid3, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.SuspendLayout()
        '
        'TabControl1
        '
        Me.TabControl1.Controls.Add(Me.TabPage1)
        Me.TabControl1.Controls.Add(Me.TabPage2)
        Me.TabControl1.Controls.Add(Me.TabPage3)
        Me.TabControl1.Controls.Add(Me.TabPage4)
        Me.TabControl1.Location = New System.Drawing.Point(0, 0)
        Me.TabControl1.Name = "TabControl1"
        Me.TabControl1.SelectedIndex = 0
        Me.TabControl1.Size = New System.Drawing.Size(798, 568)
        Me.TabControl1.TabIndex = 0
        '
        'TabPage1
        '
        Me.TabPage1.BackColor = System.Drawing.SystemColors.Control
        Me.TabPage1.Controls.Add(Me.Panel1)
        Me.TabPage1.Location = New System.Drawing.Point(4, 22)
        Me.TabPage1.Name = "TabPage1"
        Me.TabPage1.Padding = New System.Windows.Forms.Padding(3)
        Me.TabPage1.Size = New System.Drawing.Size(790, 542)
        Me.TabPage1.TabIndex = 0
        Me.TabPage1.Text = "Assessment"
        '
        'TabPage2
        '
        Me.TabPage2.BackColor = System.Drawing.SystemColors.Control
        Me.TabPage2.Controls.Add(Me.HTextBox1)
        Me.TabPage2.Controls.Add(Me.g1_Custom)
        Me.TabPage2.Controls.Add(Me.g1_Options)
        Me.TabPage2.Controls.Add(Me.g1_Cancel)
        Me.TabPage2.Controls.Add(Me.g1_OK)
        Me.TabPage2.Controls.Add(Me.g1_Delete)
        Me.TabPage2.Controls.Add(Me.g1_Edit)
        Me.TabPage2.Controls.Add(Me.g1_Insert)
        Me.TabPage2.Controls.Add(Me.DataGrid1)
        Me.TabPage2.Location = New System.Drawing.Point(4, 22)
        Me.TabPage2.Name = "TabPage2"
        Me.TabPage2.Padding = New System.Windows.Forms.Padding(3)
        Me.TabPage2.Size = New System.Drawing.Size(790, 542)
        Me.TabPage2.TabIndex = 1
        Me.TabPage2.Text = "Strengths"
        '
        'TabPage3
        '
        Me.TabPage3.BackColor = System.Drawing.SystemColors.Control
        Me.TabPage3.Controls.Add(Me.HTextBox3)
        Me.TabPage3.Controls.Add(Me.g2_Custom)
        Me.TabPage3.Controls.Add(Me.g2_Options)
        Me.TabPage3.Controls.Add(Me.g2_Cancel)
        Me.TabPage3.Controls.Add(Me.g2_OK)
        Me.TabPage3.Controls.Add(Me.g2_Delete)
        Me.TabPage3.Controls.Add(Me.g2_Edit)
        Me.TabPage3.Controls.Add(Me.g2_Insert)
        Me.TabPage3.Controls.Add(Me.DataGrid2)
        Me.TabPage3.Location = New System.Drawing.Point(4, 22)
        Me.TabPage3.Name = "TabPage3"
        Me.TabPage3.Size = New System.Drawing.Size(790, 542)
        Me.TabPage3.TabIndex = 2
        Me.TabPage3.Text = "Needs"
        '
        'TabPage4
        '
        Me.TabPage4.BackColor = System.Drawing.SystemColors.Control
        Me.TabPage4.Controls.Add(Me.ComboBox2)
        Me.TabPage4.Controls.Add(Me.Label4)
        Me.TabPage4.Controls.Add(Me.ComboBox1)
        Me.TabPage4.Controls.Add(Me.Label3)
        Me.TabPage4.Controls.Add(Me.Label2)
        Me.TabPage4.Controls.Add(Me.Label1)
        Me.TabPage4.Controls.Add(Me.HTextBox5)
        Me.TabPage4.Controls.Add(Me.HTextBox4)
        Me.TabPage4.Controls.Add(Me.g3_Custom)
        Me.TabPage4.Controls.Add(Me.g3_Options)
        Me.TabPage4.Controls.Add(Me.g3_Cancel)
        Me.TabPage4.Controls.Add(Me.g3_OK)
        Me.TabPage4.Controls.Add(Me.g3_Delete)
        Me.TabPage4.Controls.Add(Me.g3_Edit)
        Me.TabPage4.Controls.Add(Me.g3_Insert)
        Me.TabPage4.Controls.Add(Me.DataGrid3)
        Me.TabPage4.Location = New System.Drawing.Point(4, 22)
        Me.TabPage4.Name = "TabPage4"
        Me.TabPage4.Size = New System.Drawing.Size(790, 542)
        Me.TabPage4.TabIndex = 3
        Me.TabPage4.Text = "Reccomendations"
        '
        'Panel1
        '
        Me.Panel1.AutoScroll = True
        Me.Panel1.BackColor = System.Drawing.SystemColors.Control
        Me.Panel1.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D
        Me.Panel1.Location = New System.Drawing.Point(23, 10)
        Me.Panel1.Name = "Panel1"
        Me.Panel1.Size = New System.Drawing.Size(743, 486)
        Me.Panel1.TabIndex = 43
        '
        'HTextBox1
        '
        Me.HTextBox1.Location = New System.Drawing.Point(13, 318)
        Me.HTextBox1.Multiline = True
        Me.HTextBox1.Name = "HTextBox1"
        Me.HTextBox1.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.HTextBox1.Size = New System.Drawing.Size(764, 189)
        Me.HTextBox1.TabIndex = 54
        '
        'g1_Custom
        '
        Me.g1_Custom.Location = New System.Drawing.Point(268, 289)
        Me.g1_Custom.Name = "g1_Custom"
        Me.g1_Custom.Size = New System.Drawing.Size(40, 23)
        Me.g1_Custom.TabIndex = 50
        Me.g1_Custom.Text = "Custom"
        Me.g1_Custom.UseVisualStyleBackColor = True
        '
        'g1_Options
        '
        Me.g1_Options.Location = New System.Drawing.Point(229, 289)
        Me.g1_Options.Name = "g1_Options"
        Me.g1_Options.Size = New System.Drawing.Size(40, 23)
        Me.g1_Options.TabIndex = 49
        Me.g1_Options.Text = "Options"
        Me.g1_Options.UseVisualStyleBackColor = True
        '
        'g1_Cancel
        '
        Me.g1_Cancel.Location = New System.Drawing.Point(170, 289)
        Me.g1_Cancel.Name = "g1_Cancel"
        Me.g1_Cancel.Size = New System.Drawing.Size(40, 23)
        Me.g1_Cancel.TabIndex = 52
        Me.g1_Cancel.Text = "Cancel"
        Me.g1_Cancel.UseVisualStyleBackColor = True
        '
        'g1_OK
        '
        Me.g1_OK.Location = New System.Drawing.Point(131, 289)
        Me.g1_OK.Name = "g1_OK"
        Me.g1_OK.Size = New System.Drawing.Size(40, 23)
        Me.g1_OK.TabIndex = 51
        Me.g1_OK.Text = "OK"
        Me.g1_OK.UseVisualStyleBackColor = True
        '
        'g1_Delete
        '
        Me.g1_Delete.Location = New System.Drawing.Point(92, 289)
        Me.g1_Delete.Name = "g1_Delete"
        Me.g1_Delete.Size = New System.Drawing.Size(40, 23)
        Me.g1_Delete.TabIndex = 48
        Me.g1_Delete.Text = "Delete"
        Me.g1_Delete.UseVisualStyleBackColor = True
        '
        'g1_Edit
        '
        Me.g1_Edit.Location = New System.Drawing.Point(53, 289)
        Me.g1_Edit.Name = "g1_Edit"
        Me.g1_Edit.Size = New System.Drawing.Size(40, 23)
        Me.g1_Edit.TabIndex = 47
        Me.g1_Edit.Text = "Edit"
        Me.g1_Edit.UseVisualStyleBackColor = True
        '
        'g1_Insert
        '
        Me.g1_Insert.Location = New System.Drawing.Point(13, 289)
        Me.g1_Insert.Name = "g1_Insert"
        Me.g1_Insert.Size = New System.Drawing.Size(40, 23)
        Me.g1_Insert.TabIndex = 46
        Me.g1_Insert.Text = "Insert"
        Me.g1_Insert.UseVisualStyleBackColor = True
        '
        'DataGrid1
        '
        Me.DataGrid1.BackgroundColor = System.Drawing.SystemColors.Control
        Me.DataGrid1.DataMember = ""
        Me.DataGrid1.HeaderForeColor = System.Drawing.SystemColors.ControlText
        Me.DataGrid1.Location = New System.Drawing.Point(13, 13)
        Me.DataGrid1.Name = "DataGrid1"
        Me.DataGrid1.Size = New System.Drawing.Size(764, 276)
        Me.DataGrid1.TabIndex = 53
        '
        'HTextBox3
        '
        Me.HTextBox3.Location = New System.Drawing.Point(14, 320)
        Me.HTextBox3.Multiline = True
        Me.HTextBox3.Name = "HTextBox3"
        Me.HTextBox3.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.HTextBox3.Size = New System.Drawing.Size(764, 189)
        Me.HTextBox3.TabIndex = 63
        '
        'g2_Custom
        '
        Me.g2_Custom.Location = New System.Drawing.Point(267, 291)
        Me.g2_Custom.Name = "g2_Custom"
        Me.g2_Custom.Size = New System.Drawing.Size(40, 23)
        Me.g2_Custom.TabIndex = 59
        Me.g2_Custom.Text = "Custom"
        Me.g2_Custom.UseVisualStyleBackColor = True
        '
        'g2_Options
        '
        Me.g2_Options.Location = New System.Drawing.Point(228, 291)
        Me.g2_Options.Name = "g2_Options"
        Me.g2_Options.Size = New System.Drawing.Size(40, 23)
        Me.g2_Options.TabIndex = 58
        Me.g2_Options.Text = "Options"
        Me.g2_Options.UseVisualStyleBackColor = True
        '
        'g2_Cancel
        '
        Me.g2_Cancel.Location = New System.Drawing.Point(169, 291)
        Me.g2_Cancel.Name = "g2_Cancel"
        Me.g2_Cancel.Size = New System.Drawing.Size(40, 23)
        Me.g2_Cancel.TabIndex = 61
        Me.g2_Cancel.Text = "Cancel"
        Me.g2_Cancel.UseVisualStyleBackColor = True
        '
        'g2_OK
        '
        Me.g2_OK.Location = New System.Drawing.Point(130, 291)
        Me.g2_OK.Name = "g2_OK"
        Me.g2_OK.Size = New System.Drawing.Size(40, 23)
        Me.g2_OK.TabIndex = 60
        Me.g2_OK.Text = "OK"
        Me.g2_OK.UseVisualStyleBackColor = True
        '
        'g2_Delete
        '
        Me.g2_Delete.Location = New System.Drawing.Point(91, 291)
        Me.g2_Delete.Name = "g2_Delete"
        Me.g2_Delete.Size = New System.Drawing.Size(40, 23)
        Me.g2_Delete.TabIndex = 57
        Me.g2_Delete.Text = "Delete"
        Me.g2_Delete.UseVisualStyleBackColor = True
        '
        'g2_Edit
        '
        Me.g2_Edit.Location = New System.Drawing.Point(52, 291)
        Me.g2_Edit.Name = "g2_Edit"
        Me.g2_Edit.Size = New System.Drawing.Size(40, 23)
        Me.g2_Edit.TabIndex = 56
        Me.g2_Edit.Text = "Edit"
        Me.g2_Edit.UseVisualStyleBackColor = True
        '
        'g2_Insert
        '
        Me.g2_Insert.Location = New System.Drawing.Point(12, 291)
        Me.g2_Insert.Name = "g2_Insert"
        Me.g2_Insert.Size = New System.Drawing.Size(40, 23)
        Me.g2_Insert.TabIndex = 55
        Me.g2_Insert.Text = "Insert"
        Me.g2_Insert.UseVisualStyleBackColor = True
        '
        'DataGrid2
        '
        Me.DataGrid2.BackgroundColor = System.Drawing.SystemColors.Control
        Me.DataGrid2.DataMember = ""
        Me.DataGrid2.HeaderForeColor = System.Drawing.SystemColors.ControlText
        Me.DataGrid2.Location = New System.Drawing.Point(14, 15)
        Me.DataGrid2.Name = "DataGrid2"
        Me.DataGrid2.Size = New System.Drawing.Size(764, 276)
        Me.DataGrid2.TabIndex = 62
        '
        'ComboBox2
        '
        Me.ComboBox2.FormattingEnabled = True
        Me.ComboBox2.Location = New System.Drawing.Point(468, 429)
        Me.ComboBox2.Name = "ComboBox2"
        Me.ComboBox2.Size = New System.Drawing.Size(246, 21)
        Me.ComboBox2.TabIndex = 77
        '
        'Label4
        '
        Me.Label4.AutoSize = True
        Me.Label4.Location = New System.Drawing.Point(398, 433)
        Me.Label4.Name = "Label4"
        Me.Label4.Size = New System.Drawing.Size(52, 13)
        Me.Label4.TabIndex = 76
        Me.Label4.Text = "Discipline"
        '
        'ComboBox1
        '
        Me.ComboBox1.FormattingEnabled = True
        Me.ComboBox1.Location = New System.Drawing.Point(120, 429)
        Me.ComboBox1.Name = "ComboBox1"
        Me.ComboBox1.Size = New System.Drawing.Size(246, 21)
        Me.ComboBox1.TabIndex = 75
        '
        'Label3
        '
        Me.Label3.AutoSize = True
        Me.Label3.Location = New System.Drawing.Point(13, 433)
        Me.Label3.Name = "Label3"
        Me.Label3.Size = New System.Drawing.Size(93, 13)
        Me.Label3.TabIndex = 74
        Me.Label3.Text = "Recommended by"
        '
        'Label2
        '
        Me.Label2.AutoSize = True
        Me.Label2.Location = New System.Drawing.Point(401, 286)
        Me.Label2.Name = "Label2"
        Me.Label2.Size = New System.Drawing.Size(52, 13)
        Me.Label2.TabIndex = 73
        Me.Label2.Text = "Rationale"
        '
        'Label1
        '
        Me.Label1.AutoSize = True
        Me.Label1.Location = New System.Drawing.Point(13, 286)
        Me.Label1.Name = "Label1"
        Me.Label1.Size = New System.Drawing.Size(90, 13)
        Me.Label1.TabIndex = 72
        Me.Label1.Text = "Recommendation"
        '
        'HTextBox5
        '
        Me.HTextBox5.Location = New System.Drawing.Point(401, 304)
        Me.HTextBox5.Multiline = True
        Me.HTextBox5.Name = "HTextBox5"
        Me.HTextBox5.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.HTextBox5.Size = New System.Drawing.Size(376, 114)
        Me.HTextBox5.TabIndex = 71
        '
        'HTextBox4
        '
        Me.HTextBox4.Location = New System.Drawing.Point(13, 304)
        Me.HTextBox4.Multiline = True
        Me.HTextBox4.Name = "HTextBox4"
        Me.HTextBox4.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.HTextBox4.Size = New System.Drawing.Size(374, 114)
        Me.HTextBox4.TabIndex = 70
        '
        'g3_Custom
        '
        Me.g3_Custom.Location = New System.Drawing.Point(268, 256)
        Me.g3_Custom.Name = "g3_Custom"
        Me.g3_Custom.Size = New System.Drawing.Size(40, 23)
        Me.g3_Custom.TabIndex = 66
        Me.g3_Custom.Text = "Custom"
        Me.g3_Custom.UseVisualStyleBackColor = True
        '
        'g3_Options
        '
        Me.g3_Options.Location = New System.Drawing.Point(229, 256)
        Me.g3_Options.Name = "g3_Options"
        Me.g3_Options.Size = New System.Drawing.Size(40, 23)
        Me.g3_Options.TabIndex = 65
        Me.g3_Options.Text = "Options"
        Me.g3_Options.UseVisualStyleBackColor = True
        '
        'g3_Cancel
        '
        Me.g3_Cancel.Location = New System.Drawing.Point(170, 256)
        Me.g3_Cancel.Name = "g3_Cancel"
        Me.g3_Cancel.Size = New System.Drawing.Size(40, 23)
        Me.g3_Cancel.TabIndex = 68
        Me.g3_Cancel.Text = "Cancel"
        Me.g3_Cancel.UseVisualStyleBackColor = True
        '
        'g3_OK
        '
        Me.g3_OK.Location = New System.Drawing.Point(131, 256)
        Me.g3_OK.Name = "g3_OK"
        Me.g3_OK.Size = New System.Drawing.Size(40, 23)
        Me.g3_OK.TabIndex = 67
        Me.g3_OK.Text = "OK"
        Me.g3_OK.UseVisualStyleBackColor = True
        '
        'g3_Delete
        '
        Me.g3_Delete.Location = New System.Drawing.Point(92, 256)
        Me.g3_Delete.Name = "g3_Delete"
        Me.g3_Delete.Size = New System.Drawing.Size(40, 23)
        Me.g3_Delete.TabIndex = 64
        Me.g3_Delete.Text = "Delete"
        Me.g3_Delete.UseVisualStyleBackColor = True
        '
        'g3_Edit
        '
        Me.g3_Edit.Location = New System.Drawing.Point(53, 256)
        Me.g3_Edit.Name = "g3_Edit"
        Me.g3_Edit.Size = New System.Drawing.Size(40, 23)
        Me.g3_Edit.TabIndex = 63
        Me.g3_Edit.Text = "Edit"
        Me.g3_Edit.UseVisualStyleBackColor = True
        '
        'g3_Insert
        '
        Me.g3_Insert.Location = New System.Drawing.Point(13, 256)
        Me.g3_Insert.Name = "g3_Insert"
        Me.g3_Insert.Size = New System.Drawing.Size(40, 23)
        Me.g3_Insert.TabIndex = 62
        Me.g3_Insert.Text = "Insert"
        Me.g3_Insert.UseVisualStyleBackColor = True
        '
        'DataGrid3
        '
        Me.DataGrid3.BackgroundColor = System.Drawing.SystemColors.Control
        Me.DataGrid3.DataMember = ""
        Me.DataGrid3.HeaderForeColor = System.Drawing.SystemColors.ControlText
        Me.DataGrid3.Location = New System.Drawing.Point(13, 13)
        Me.DataGrid3.Name = "DataGrid3"
        Me.DataGrid3.Size = New System.Drawing.Size(764, 243)
        Me.DataGrid3.TabIndex = 69
        '
        'cntAssessor
        '
        Me.AutoScaleDimensions = New System.Drawing.SizeF(6.0!, 13.0!)
        Me.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font
        Me.Controls.Add(Me.TabControl1)
        Me.Name = "cntAssessor"
        Me.Size = New System.Drawing.Size(800, 600)
        Me.TabControl1.ResumeLayout(False)
        Me.TabPage1.ResumeLayout(False)
        Me.TabPage2.ResumeLayout(False)
        Me.TabPage2.PerformLayout()
        Me.TabPage3.ResumeLayout(False)
        Me.TabPage3.PerformLayout()
        Me.TabPage4.ResumeLayout(False)
        Me.TabPage4.PerformLayout()
        CType(Me.DataGrid1, System.ComponentModel.ISupportInitialize).EndInit()
        CType(Me.DataGrid2, System.ComponentModel.ISupportInitialize).EndInit()
        CType(Me.DataGrid3, System.ComponentModel.ISupportInitialize).EndInit()
        Me.ResumeLayout(False)

    End Sub
    Friend WithEvents TabControl1 As System.Windows.Forms.TabControl
    Friend WithEvents TabPage1 As System.Windows.Forms.TabPage
    Friend WithEvents TabPage2 As System.Windows.Forms.TabPage
    Friend WithEvents TabPage3 As System.Windows.Forms.TabPage
    Friend WithEvents TabPage4 As System.Windows.Forms.TabPage
    Friend WithEvents Panel1 As System.Windows.Forms.Panel
    Friend WithEvents HTextBox1 As PPSmain.HTextBox
    Friend WithEvents g1_Custom As System.Windows.Forms.Button
    Friend WithEvents g1_Options As System.Windows.Forms.Button
    Friend WithEvents g1_Cancel As System.Windows.Forms.Button
    Friend WithEvents g1_OK As System.Windows.Forms.Button
    Friend WithEvents g1_Delete As System.Windows.Forms.Button
    Friend WithEvents g1_Edit As System.Windows.Forms.Button
    Friend WithEvents g1_Insert As System.Windows.Forms.Button
    Friend WithEvents DataGrid1 As System.Windows.Forms.DataGrid
    Friend WithEvents HTextBox3 As PPSmain.HTextBox
    Friend WithEvents g2_Custom As System.Windows.Forms.Button
    Friend WithEvents g2_Options As System.Windows.Forms.Button
    Friend WithEvents g2_Cancel As System.Windows.Forms.Button
    Friend WithEvents g2_OK As System.Windows.Forms.Button
    Friend WithEvents g2_Delete As System.Windows.Forms.Button
    Friend WithEvents g2_Edit As System.Windows.Forms.Button
    Friend WithEvents g2_Insert As System.Windows.Forms.Button
    Friend WithEvents DataGrid2 As System.Windows.Forms.DataGrid
    Friend WithEvents ComboBox2 As System.Windows.Forms.ComboBox
    Friend WithEvents Label4 As System.Windows.Forms.Label
    Friend WithEvents ComboBox1 As System.Windows.Forms.ComboBox
    Friend WithEvents Label3 As System.Windows.Forms.Label
    Friend WithEvents Label2 As System.Windows.Forms.Label
    Friend WithEvents Label1 As System.Windows.Forms.Label
    Friend WithEvents HTextBox5 As PPSmain.HTextBox
    Friend WithEvents HTextBox4 As PPSmain.HTextBox
    Friend WithEvents g3_Custom As System.Windows.Forms.Button
    Friend WithEvents g3_Options As System.Windows.Forms.Button
    Friend WithEvents g3_Cancel As System.Windows.Forms.Button
    Friend WithEvents g3_OK As System.Windows.Forms.Button
    Friend WithEvents g3_Delete As System.Windows.Forms.Button
    Friend WithEvents g3_Edit As System.Windows.Forms.Button
    Friend WithEvents g3_Insert As System.Windows.Forms.Button
    Friend WithEvents DataGrid3 As System.Windows.Forms.DataGrid

End Class
