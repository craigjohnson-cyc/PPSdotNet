<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class BillGroups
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

    'Required by the Windows Form Designer
    Private components As System.ComponentModel.IContainer
    Friend WithEvents g1Cancel As System.Windows.Forms.Button
    Friend WithEvents g1OK As System.Windows.Forms.Button
    Friend WithEvents g1Delete As System.Windows.Forms.Button
    Friend WithEvents g1Edit As System.Windows.Forms.Button
    Friend WithEvents g1Insert As System.Windows.Forms.Button
    Friend WithEvents DataGrid1 As System.Windows.Forms.DataGrid
    Friend WithEvents Label1 As System.Windows.Forms.Label
    Friend WithEvents Check1 As System.Windows.Forms.CheckBox
    Friend WithEvents Label2 As System.Windows.Forms.Label
    Friend WithEvents Label3 As System.Windows.Forms.Label
    Friend WithEvents Label4 As System.Windows.Forms.Label
    Friend WithEvents Combo1 As System.Windows.Forms.ComboBox
    Friend WithEvents Combo2 As System.Windows.Forms.ComboBox
    Friend WithEvents Text1 As System.Windows.Forms.TextBox
    Friend WithEvents Label5 As System.Windows.Forms.Label
    Friend WithEvents Combo6 As System.Windows.Forms.ComboBox
    Friend WithEvents Label6 As System.Windows.Forms.Label
    Friend WithEvents Combo3 As System.Windows.Forms.ComboBox
    Friend WithEvents Label7 As System.Windows.Forms.Label
    Friend WithEvents Text5 As System.Windows.Forms.TextBox
    Friend WithEvents progtype_Combo As System.Windows.Forms.ComboBox
    Friend WithEvents Label8 As System.Windows.Forms.Label
    Friend WithEvents Label9 As System.Windows.Forms.Label
    Friend WithEvents Label10 As System.Windows.Forms.Label
    Friend WithEvents Combo4 As System.Windows.Forms.ComboBox
    Friend WithEvents Combo5 As System.Windows.Forms.ComboBox
    Friend WithEvents g2Cancel As System.Windows.Forms.Button
    Friend WithEvents g2Ok As System.Windows.Forms.Button
    Friend WithEvents g2Delete As System.Windows.Forms.Button
    Friend WithEvents g2Edit As System.Windows.Forms.Button
    Friend WithEvents g2Insert As System.Windows.Forms.Button
    Friend WithEvents DataGrid2 As System.Windows.Forms.DataGrid
    Friend WithEvents Label11 As System.Windows.Forms.Label
    Friend WithEvents Text2 As System.Windows.Forms.TextBox
    Friend WithEvents Combo7 As System.Windows.Forms.ComboBox
    Friend WithEvents Label12 As System.Windows.Forms.Label

    'NOTE: The following procedure is required by the Windows Form Designer
    'It can be modified using the Windows Form Designer.  
    'Do not modify it using the code editor.
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()
        Dim resources As System.ComponentModel.ComponentResourceManager = New System.ComponentModel.ComponentResourceManager(GetType(BillGroups))
        Me.g1Cancel = New System.Windows.Forms.Button
        Me.g1OK = New System.Windows.Forms.Button
        Me.g1Delete = New System.Windows.Forms.Button
        Me.g1Edit = New System.Windows.Forms.Button
        Me.g1Insert = New System.Windows.Forms.Button
        Me.DataGrid1 = New System.Windows.Forms.DataGrid
        Me.Label1 = New System.Windows.Forms.Label
        Me.Check1 = New System.Windows.Forms.CheckBox
        Me.Label2 = New System.Windows.Forms.Label
        Me.Label3 = New System.Windows.Forms.Label
        Me.Label4 = New System.Windows.Forms.Label
        Me.Combo1 = New System.Windows.Forms.ComboBox
        Me.Combo2 = New System.Windows.Forms.ComboBox
        Me.Text1 = New System.Windows.Forms.TextBox
        Me.Label5 = New System.Windows.Forms.Label
        Me.Combo6 = New System.Windows.Forms.ComboBox
        Me.Label6 = New System.Windows.Forms.Label
        Me.Combo3 = New System.Windows.Forms.ComboBox
        Me.Label7 = New System.Windows.Forms.Label
        Me.Text5 = New System.Windows.Forms.TextBox
        Me.progtype_Combo = New System.Windows.Forms.ComboBox
        Me.Label8 = New System.Windows.Forms.Label
        Me.Label9 = New System.Windows.Forms.Label
        Me.Label10 = New System.Windows.Forms.Label
        Me.Combo4 = New System.Windows.Forms.ComboBox
        Me.Combo5 = New System.Windows.Forms.ComboBox
        Me.g2Cancel = New System.Windows.Forms.Button
        Me.g2Ok = New System.Windows.Forms.Button
        Me.g2Delete = New System.Windows.Forms.Button
        Me.g2Edit = New System.Windows.Forms.Button
        Me.g2Insert = New System.Windows.Forms.Button
        Me.DataGrid2 = New System.Windows.Forms.DataGrid
        Me.Label11 = New System.Windows.Forms.Label
        Me.Text2 = New System.Windows.Forms.TextBox
        Me.Combo7 = New System.Windows.Forms.ComboBox
        Me.Label12 = New System.Windows.Forms.Label
        CType(Me.DataGrid1, System.ComponentModel.ISupportInitialize).BeginInit()
        CType(Me.DataGrid2, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.SuspendLayout()
        '
        'g1Cancel
        '
        Me.g1Cancel.Location = New System.Drawing.Point(697, 138)
        Me.g1Cancel.Name = "g1Cancel"
        Me.g1Cancel.Size = New System.Drawing.Size(84, 24)
        Me.g1Cancel.TabIndex = 53
        Me.g1Cancel.Text = "Cancel"
        '
        'g1OK
        '
        Me.g1OK.Location = New System.Drawing.Point(603, 138)
        Me.g1OK.Name = "g1OK"
        Me.g1OK.Size = New System.Drawing.Size(84, 24)
        Me.g1OK.TabIndex = 52
        Me.g1OK.Text = "OK"
        '
        'g1Delete
        '
        Me.g1Delete.Location = New System.Drawing.Point(206, 138)
        Me.g1Delete.Name = "g1Delete"
        Me.g1Delete.Size = New System.Drawing.Size(84, 24)
        Me.g1Delete.TabIndex = 51
        Me.g1Delete.Text = "Delete"
        '
        'g1Edit
        '
        Me.g1Edit.Location = New System.Drawing.Point(102, 138)
        Me.g1Edit.Name = "g1Edit"
        Me.g1Edit.Size = New System.Drawing.Size(84, 24)
        Me.g1Edit.TabIndex = 50
        Me.g1Edit.Text = "Edit"
        '
        'g1Insert
        '
        Me.g1Insert.Location = New System.Drawing.Point(6, 138)
        Me.g1Insert.Name = "g1Insert"
        Me.g1Insert.Size = New System.Drawing.Size(84, 24)
        Me.g1Insert.TabIndex = 49
        Me.g1Insert.Text = "Insert"
        '
        'DataGrid1
        '
        Me.DataGrid1.BackgroundColor = System.Drawing.SystemColors.Control
        Me.DataGrid1.DataMember = ""
        Me.DataGrid1.HeaderForeColor = System.Drawing.SystemColors.ControlText
        Me.DataGrid1.Location = New System.Drawing.Point(9, 4)
        Me.DataGrid1.Name = "DataGrid1"
        Me.DataGrid1.Size = New System.Drawing.Size(772, 132)
        Me.DataGrid1.TabIndex = 48
        '
        'Label1
        '
        Me.Label1.AutoSize = True
        Me.Label1.Location = New System.Drawing.Point(12, 170)
        Me.Label1.Name = "Label1"
        Me.Label1.Size = New System.Drawing.Size(406, 13)
        Me.Label1.TabIndex = 54
        Me.Label1.Text = "Leave External Provider blank when services are provided by staff with a Provider" & _
            " ID"
        '
        'Check1
        '
        Me.Check1.AutoSize = True
        Me.Check1.Enabled = False
        Me.Check1.Location = New System.Drawing.Point(554, 168)
        Me.Check1.Name = "Check1"
        Me.Check1.Size = New System.Drawing.Size(65, 17)
        Me.Check1.TabIndex = 55
        Me.Check1.Text = "Billable?"
        Me.Check1.UseVisualStyleBackColor = True
        '
        'Label2
        '
        Me.Label2.AutoSize = True
        Me.Label2.Location = New System.Drawing.Point(12, 191)
        Me.Label2.Name = "Label2"
        Me.Label2.Size = New System.Drawing.Size(87, 13)
        Me.Label2.TabIndex = 56
        Me.Label2.Text = "External Provider"
        '
        'Label3
        '
        Me.Label3.AutoSize = True
        Me.Label3.Location = New System.Drawing.Point(328, 191)
        Me.Label3.Name = "Label3"
        Me.Label3.Size = New System.Drawing.Size(90, 13)
        Me.Label3.TabIndex = 57
        Me.Label3.Text = "Responsible Staff"
        '
        'Label4
        '
        Me.Label4.AutoSize = True
        Me.Label4.Location = New System.Drawing.Point(648, 191)
        Me.Label4.Name = "Label4"
        Me.Label4.Size = New System.Drawing.Size(18, 13)
        Me.Label4.TabIndex = 58
        Me.Label4.Text = "ID"
        '
        'Combo1
        '
        Me.Combo1.FormattingEnabled = True
        Me.Combo1.Location = New System.Drawing.Point(112, 187)
        Me.Combo1.Name = "Combo1"
        Me.Combo1.Size = New System.Drawing.Size(207, 21)
        Me.Combo1.TabIndex = 59
        '
        'Combo2
        '
        Me.Combo2.FormattingEnabled = True
        Me.Combo2.Location = New System.Drawing.Point(428, 187)
        Me.Combo2.Name = "Combo2"
        Me.Combo2.Size = New System.Drawing.Size(207, 21)
        Me.Combo2.TabIndex = 60
        '
        'Text1
        '
        Me.Text1.Enabled = False
        Me.Text1.Location = New System.Drawing.Point(673, 187)
        Me.Text1.Name = "Text1"
        Me.Text1.Size = New System.Drawing.Size(54, 20)
        Me.Text1.TabIndex = 61
        '
        'Label5
        '
        Me.Label5.AutoSize = True
        Me.Label5.Location = New System.Drawing.Point(12, 219)
        Me.Label5.Name = "Label5"
        Me.Label5.Size = New System.Drawing.Size(56, 13)
        Me.Label5.TabIndex = 62
        Me.Label5.Text = "Procedure"
        '
        'Combo6
        '
        Me.Combo6.Font = New System.Drawing.Font("Courier New", 9.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Combo6.FormattingEnabled = True
        Me.Combo6.Location = New System.Drawing.Point(83, 216)
        Me.Combo6.Name = "Combo6"
        Me.Combo6.Size = New System.Drawing.Size(698, 23)
        Me.Combo6.TabIndex = 63
        '
        'Label6
        '
        Me.Label6.AutoSize = True
        Me.Label6.Location = New System.Drawing.Point(12, 248)
        Me.Label6.Name = "Label6"
        Me.Label6.Size = New System.Drawing.Size(70, 13)
        Me.Label6.TabIndex = 64
        Me.Label6.Text = "Type of Units"
        '
        'Combo3
        '
        Me.Combo3.FormattingEnabled = True
        Me.Combo3.Location = New System.Drawing.Point(88, 245)
        Me.Combo3.Name = "Combo3"
        Me.Combo3.Size = New System.Drawing.Size(138, 21)
        Me.Combo3.TabIndex = 65
        '
        'Label7
        '
        Me.Label7.AutoSize = True
        Me.Label7.Location = New System.Drawing.Point(253, 248)
        Me.Label7.Name = "Label7"
        Me.Label7.Size = New System.Drawing.Size(50, 13)
        Me.Label7.TabIndex = 66
        Me.Label7.Text = "Unit Cost"
        '
        'Text5
        '
        Me.Text5.Location = New System.Drawing.Point(309, 245)
        Me.Text5.Name = "Text5"
        Me.Text5.Size = New System.Drawing.Size(94, 20)
        Me.Text5.TabIndex = 67
        '
        'progtype_Combo
        '
        Me.progtype_Combo.FormattingEnabled = True
        Me.progtype_Combo.Location = New System.Drawing.Point(574, 245)
        Me.progtype_Combo.Name = "progtype_Combo"
        Me.progtype_Combo.Size = New System.Drawing.Size(138, 21)
        Me.progtype_Combo.TabIndex = 68
        '
        'Label8
        '
        Me.Label8.AutoSize = True
        Me.Label8.Location = New System.Drawing.Point(537, 248)
        Me.Label8.Name = "Label8"
        Me.Label8.Size = New System.Drawing.Size(31, 13)
        Me.Label8.TabIndex = 69
        Me.Label8.Text = "Type"
        '
        'Label9
        '
        Me.Label9.AutoSize = True
        Me.Label9.Location = New System.Drawing.Point(12, 276)
        Me.Label9.Name = "Label9"
        Me.Label9.Size = New System.Drawing.Size(82, 13)
        Me.Label9.TabIndex = 70
        Me.Label9.Text = "Funding Source"
        '
        'Label10
        '
        Me.Label10.AutoSize = True
        Me.Label10.Location = New System.Drawing.Point(340, 276)
        Me.Label10.Name = "Label10"
        Me.Label10.Size = New System.Drawing.Size(87, 13)
        Me.Label10.TabIndex = 71
        Me.Label10.Text = "Billing Frequency"
        '
        'Combo4
        '
        Me.Combo4.FormattingEnabled = True
        Me.Combo4.Location = New System.Drawing.Point(104, 273)
        Me.Combo4.Name = "Combo4"
        Me.Combo4.Size = New System.Drawing.Size(138, 21)
        Me.Combo4.TabIndex = 72
        '
        'Combo5
        '
        Me.Combo5.FormattingEnabled = True
        Me.Combo5.Location = New System.Drawing.Point(438, 273)
        Me.Combo5.Name = "Combo5"
        Me.Combo5.Size = New System.Drawing.Size(138, 21)
        Me.Combo5.TabIndex = 73
        '
        'g2Cancel
        '
        Me.g2Cancel.Location = New System.Drawing.Point(694, 480)
        Me.g2Cancel.Name = "g2Cancel"
        Me.g2Cancel.Size = New System.Drawing.Size(88, 24)
        Me.g2Cancel.TabIndex = 79
        Me.g2Cancel.Text = "Cancel"
        '
        'g2Ok
        '
        Me.g2Ok.Location = New System.Drawing.Point(604, 480)
        Me.g2Ok.Name = "g2Ok"
        Me.g2Ok.Size = New System.Drawing.Size(88, 24)
        Me.g2Ok.TabIndex = 78
        Me.g2Ok.Text = "OK"
        '
        'g2Delete
        '
        Me.g2Delete.Location = New System.Drawing.Point(206, 480)
        Me.g2Delete.Name = "g2Delete"
        Me.g2Delete.Size = New System.Drawing.Size(88, 24)
        Me.g2Delete.TabIndex = 77
        Me.g2Delete.Text = "Delete"
        '
        'g2Edit
        '
        Me.g2Edit.Location = New System.Drawing.Point(102, 480)
        Me.g2Edit.Name = "g2Edit"
        Me.g2Edit.Size = New System.Drawing.Size(88, 24)
        Me.g2Edit.TabIndex = 76
        Me.g2Edit.Text = "Edit"
        '
        'g2Insert
        '
        Me.g2Insert.Location = New System.Drawing.Point(6, 480)
        Me.g2Insert.Name = "g2Insert"
        Me.g2Insert.Size = New System.Drawing.Size(88, 24)
        Me.g2Insert.TabIndex = 75
        Me.g2Insert.Text = "Insert"
        '
        'DataGrid2
        '
        Me.DataGrid2.BackgroundColor = System.Drawing.SystemColors.Control
        Me.DataGrid2.DataMember = ""
        Me.DataGrid2.HeaderForeColor = System.Drawing.SystemColors.ControlText
        Me.DataGrid2.Location = New System.Drawing.Point(6, 300)
        Me.DataGrid2.Name = "DataGrid2"
        Me.DataGrid2.Size = New System.Drawing.Size(776, 179)
        Me.DataGrid2.TabIndex = 74
        '
        'Label11
        '
        Me.Label11.AutoSize = True
        Me.Label11.Location = New System.Drawing.Point(12, 516)
        Me.Label11.Name = "Label11"
        Me.Label11.Size = New System.Drawing.Size(142, 13)
        Me.Label11.TabIndex = 80
        Me.Label11.Text = "External Provider for member"
        '
        'Text2
        '
        Me.Text2.Enabled = False
        Me.Text2.Location = New System.Drawing.Point(415, 513)
        Me.Text2.Name = "Text2"
        Me.Text2.Size = New System.Drawing.Size(50, 20)
        Me.Text2.TabIndex = 83
        '
        'Combo7
        '
        Me.Combo7.FormattingEnabled = True
        Me.Combo7.Location = New System.Drawing.Point(170, 513)
        Me.Combo7.Name = "Combo7"
        Me.Combo7.Size = New System.Drawing.Size(207, 21)
        Me.Combo7.TabIndex = 82
        '
        'Label12
        '
        Me.Label12.AutoSize = True
        Me.Label12.Location = New System.Drawing.Point(390, 517)
        Me.Label12.Name = "Label12"
        Me.Label12.Size = New System.Drawing.Size(18, 13)
        Me.Label12.TabIndex = 81
        Me.Label12.Text = "ID"
        '
        'BillGroups
        '
        Me.AutoScaleBaseSize = New System.Drawing.Size(5, 13)
        Me.ClientSize = New System.Drawing.Size(792, 566)
        Me.Controls.Add(Me.Text2)
        Me.Controls.Add(Me.Combo7)
        Me.Controls.Add(Me.Label12)
        Me.Controls.Add(Me.Label11)
        Me.Controls.Add(Me.g2Cancel)
        Me.Controls.Add(Me.g2Ok)
        Me.Controls.Add(Me.g2Delete)
        Me.Controls.Add(Me.g2Edit)
        Me.Controls.Add(Me.g2Insert)
        Me.Controls.Add(Me.DataGrid2)
        Me.Controls.Add(Me.Combo5)
        Me.Controls.Add(Me.Combo4)
        Me.Controls.Add(Me.Label10)
        Me.Controls.Add(Me.Label9)
        Me.Controls.Add(Me.Label8)
        Me.Controls.Add(Me.progtype_Combo)
        Me.Controls.Add(Me.Text5)
        Me.Controls.Add(Me.Label7)
        Me.Controls.Add(Me.Combo3)
        Me.Controls.Add(Me.Label6)
        Me.Controls.Add(Me.Combo6)
        Me.Controls.Add(Me.Label5)
        Me.Controls.Add(Me.Text1)
        Me.Controls.Add(Me.Combo2)
        Me.Controls.Add(Me.Combo1)
        Me.Controls.Add(Me.Label4)
        Me.Controls.Add(Me.Label3)
        Me.Controls.Add(Me.Label2)
        Me.Controls.Add(Me.Check1)
        Me.Controls.Add(Me.Label1)
        Me.Controls.Add(Me.g1Cancel)
        Me.Controls.Add(Me.g1OK)
        Me.Controls.Add(Me.g1Delete)
        Me.Controls.Add(Me.g1Edit)
        Me.Controls.Add(Me.g1Insert)
        Me.Controls.Add(Me.DataGrid1)
        Me.Icon = CType(resources.GetObject("$this.Icon"), System.Drawing.Icon)
        Me.Name = "BillGroups"
        Me.Text = "The Personal Planning System - Group Attendance Setup"
        Me.Controls.SetChildIndex(Me.DataGrid1, 0)
        Me.Controls.SetChildIndex(Me.g1Insert, 0)
        Me.Controls.SetChildIndex(Me.g1Edit, 0)
        Me.Controls.SetChildIndex(Me.g1Delete, 0)
        Me.Controls.SetChildIndex(Me.g1OK, 0)
        Me.Controls.SetChildIndex(Me.g1Cancel, 0)
        Me.Controls.SetChildIndex(Me.Label1, 0)
        Me.Controls.SetChildIndex(Me.Check1, 0)
        Me.Controls.SetChildIndex(Me.Label2, 0)
        Me.Controls.SetChildIndex(Me.Label3, 0)
        Me.Controls.SetChildIndex(Me.Label4, 0)
        Me.Controls.SetChildIndex(Me.Combo1, 0)
        Me.Controls.SetChildIndex(Me.Combo2, 0)
        Me.Controls.SetChildIndex(Me.Text1, 0)
        Me.Controls.SetChildIndex(Me.Label5, 0)
        Me.Controls.SetChildIndex(Me.Combo6, 0)
        Me.Controls.SetChildIndex(Me.Label6, 0)
        Me.Controls.SetChildIndex(Me.Combo3, 0)
        Me.Controls.SetChildIndex(Me.Label7, 0)
        Me.Controls.SetChildIndex(Me.Text5, 0)
        Me.Controls.SetChildIndex(Me.progtype_Combo, 0)
        Me.Controls.SetChildIndex(Me.Label8, 0)
        Me.Controls.SetChildIndex(Me.Label9, 0)
        Me.Controls.SetChildIndex(Me.Label10, 0)
        Me.Controls.SetChildIndex(Me.Combo4, 0)
        Me.Controls.SetChildIndex(Me.Combo5, 0)
        Me.Controls.SetChildIndex(Me.DataGrid2, 0)
        Me.Controls.SetChildIndex(Me.g2Insert, 0)
        Me.Controls.SetChildIndex(Me.g2Edit, 0)
        Me.Controls.SetChildIndex(Me.g2Delete, 0)
        Me.Controls.SetChildIndex(Me.g2Ok, 0)
        Me.Controls.SetChildIndex(Me.g2Cancel, 0)
        Me.Controls.SetChildIndex(Me.Label11, 0)
        Me.Controls.SetChildIndex(Me.Label12, 0)
        Me.Controls.SetChildIndex(Me.Combo7, 0)
        Me.Controls.SetChildIndex(Me.Text2, 0)
        Me.Controls.SetChildIndex(Me.btnOK, 0)
        Me.Controls.SetChildIndex(Me.btnCancel, 0)
        Me.Controls.SetChildIndex(Me.btnApply, 0)
        Me.Controls.SetChildIndex(Me.btnSpellChkr, 0)
        CType(Me.DataGrid1, System.ComponentModel.ISupportInitialize).EndInit()
        CType(Me.DataGrid2, System.ComponentModel.ISupportInitialize).EndInit()
        Me.ResumeLayout(False)
        Me.PerformLayout()

    End Sub

    Public Sub New()

        ' This call is required by the Windows Form Designer.
        InitializeComponent()

        ' Add any initialization after the InitializeComponent() call.
        'cusBehaviorBillGroups = New cusBehaviorBillGroups

    End Sub
End Class
