<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class Providers
    Inherits PPSmain.gForm


#Region " Windows Form Designer generated code "

    Public Sub New()
        MyBase.New()

        'This call is required by the Windows Form Designer.
        InitializeComponent()

        'Add any initialization after the InitializeComponent() call
        'cusBehaviorProviders = New cusBehaviorProviders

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
    'Friend WithEvents FormCancel As System.Windows.Forms.Button
    'Friend WithEvents FormOK As System.Windows.Forms.Button
    'Friend WithEvents FormApply As System.Windows.Forms.Button
    Friend WithEvents DataGrid1 As System.Windows.Forms.DataGrid
    Friend WithEvents GroupBox1 As System.Windows.Forms.GroupBox
    Friend WithEvents Provider_Name As HTextBox
    Friend WithEvents Address_1 As HTextBox
    Friend WithEvents Address_2 As HTextBox
    Friend WithEvents City As System.Windows.Forms.TextBox
    Friend WithEvents Zip As HTextBox
    Friend WithEvents Text3 As HTextBox
    Friend WithEvents Label1 As System.Windows.Forms.Label
    Friend WithEvents Label2 As System.Windows.Forms.Label
    Friend WithEvents Label3 As System.Windows.Forms.Label
    Friend WithEvents Label4 As System.Windows.Forms.Label
    Friend WithEvents Label5 As System.Windows.Forms.Label
    Friend WithEvents Label6 As System.Windows.Forms.Label
    Friend WithEvents Text4 As HTextBox
    Friend WithEvents Text5 As HTextBox
    Friend WithEvents Text6 As HTextBox
    Friend WithEvents Text7 As HTextBox
    Friend WithEvents Edit1 As System.Windows.Forms.TextBox
    Friend WithEvents ComboBox1 As System.Windows.Forms.ComboBox
    Friend WithEvents Type_Combo As System.Windows.Forms.ComboBox
    Friend WithEvents gInsert As System.Windows.Forms.Button
    Friend WithEvents gEdit As System.Windows.Forms.Button
    Friend WithEvents gDelete As System.Windows.Forms.Button
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()
        Dim resources As System.ComponentModel.ComponentResourceManager = New System.ComponentModel.ComponentResourceManager(GetType(Providers))
        Me.DataGrid1 = New System.Windows.Forms.DataGrid
        Me.GroupBox1 = New System.Windows.Forms.GroupBox
        Me.Type_Combo = New System.Windows.Forms.ComboBox
        Me.ComboBox1 = New System.Windows.Forms.ComboBox
        Me.Edit1 = New System.Windows.Forms.TextBox
        Me.Text7 = New PPSmain.HTextBox
        Me.Text6 = New PPSmain.HTextBox
        Me.Text5 = New PPSmain.HTextBox
        Me.Text4 = New PPSmain.HTextBox
        Me.Label6 = New System.Windows.Forms.Label
        Me.Label5 = New System.Windows.Forms.Label
        Me.Label4 = New System.Windows.Forms.Label
        Me.Label3 = New System.Windows.Forms.Label
        Me.Label2 = New System.Windows.Forms.Label
        Me.Label1 = New System.Windows.Forms.Label
        Me.Text3 = New PPSmain.HTextBox
        Me.Zip = New PPSmain.HTextBox
        Me.City = New System.Windows.Forms.TextBox
        Me.Address_2 = New PPSmain.HTextBox
        Me.Address_1 = New PPSmain.HTextBox
        Me.Provider_Name = New PPSmain.HTextBox
        Me.gInsert = New System.Windows.Forms.Button
        Me.gEdit = New System.Windows.Forms.Button
        Me.gDelete = New System.Windows.Forms.Button
        CType(Me.DataGrid1, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.GroupBox1.SuspendLayout()
        Me.SuspendLayout()
        '
        'DataGrid1
        '
        Me.DataGrid1.BackgroundColor = System.Drawing.SystemColors.Control
        Me.DataGrid1.CaptionBackColor = System.Drawing.SystemColors.Control
        Me.DataGrid1.DataMember = ""
        Me.DataGrid1.HeaderForeColor = System.Drawing.SystemColors.ControlText
        Me.DataGrid1.Location = New System.Drawing.Point(8, 20)
        Me.DataGrid1.Name = "DataGrid1"
        Me.DataGrid1.Size = New System.Drawing.Size(400, 484)
        Me.DataGrid1.TabIndex = 7
        '
        'GroupBox1
        '
        Me.GroupBox1.Controls.Add(Me.Type_Combo)
        Me.GroupBox1.Controls.Add(Me.ComboBox1)
        Me.GroupBox1.Controls.Add(Me.Edit1)
        Me.GroupBox1.Controls.Add(Me.Text7)
        Me.GroupBox1.Controls.Add(Me.Text6)
        Me.GroupBox1.Controls.Add(Me.Text5)
        Me.GroupBox1.Controls.Add(Me.Text4)
        Me.GroupBox1.Controls.Add(Me.Label6)
        Me.GroupBox1.Controls.Add(Me.Label5)
        Me.GroupBox1.Controls.Add(Me.Label4)
        Me.GroupBox1.Controls.Add(Me.Label3)
        Me.GroupBox1.Controls.Add(Me.Label2)
        Me.GroupBox1.Controls.Add(Me.Label1)
        Me.GroupBox1.Controls.Add(Me.Text3)
        Me.GroupBox1.Controls.Add(Me.Zip)
        Me.GroupBox1.Controls.Add(Me.City)
        Me.GroupBox1.Controls.Add(Me.Address_2)
        Me.GroupBox1.Controls.Add(Me.Address_1)
        Me.GroupBox1.Controls.Add(Me.Provider_Name)
        Me.GroupBox1.Location = New System.Drawing.Point(416, 16)
        Me.GroupBox1.Name = "GroupBox1"
        Me.GroupBox1.Size = New System.Drawing.Size(368, 512)
        Me.GroupBox1.TabIndex = 8
        Me.GroupBox1.TabStop = False
        '
        'Type_Combo
        '
        Me.Type_Combo.FormattingEnabled = True
        Me.Type_Combo.Location = New System.Drawing.Point(128, 200)
        Me.Type_Combo.Name = "Type_Combo"
        Me.Type_Combo.Size = New System.Drawing.Size(160, 21)
        Me.Type_Combo.TabIndex = 7
        Me.Type_Combo.Text = "Type_Combo"
        '
        'ComboBox1
        '
        Me.ComboBox1.FormattingEnabled = True
        Me.ComboBox1.Location = New System.Drawing.Point(168, 136)
        Me.ComboBox1.Name = "ComboBox1"
        Me.ComboBox1.Size = New System.Drawing.Size(72, 21)
        Me.ComboBox1.TabIndex = 4
        Me.ComboBox1.Text = "ComboBox1"
        '
        'Edit1
        '
        Me.Edit1.AcceptsReturn = True
        Me.Edit1.AcceptsTab = True
        Me.Edit1.Location = New System.Drawing.Point(16, 392)
        Me.Edit1.Multiline = True
        Me.Edit1.Name = "Edit1"
        Me.Edit1.Size = New System.Drawing.Size(344, 112)
        Me.Edit1.TabIndex = 12
        Me.Edit1.Text = "Edit1"
        '
        'Text7
        '
        Me.Text7.Location = New System.Drawing.Point(88, 328)
        Me.Text7.Name = "Text7"
        Me.Text7.Size = New System.Drawing.Size(200, 20)
        Me.Text7.TabIndex = 11
        Me.Text7.Text = "Text7"
        '
        'Text6
        '
        Me.Text6.Location = New System.Drawing.Point(88, 296)
        Me.Text6.Name = "Text6"
        Me.Text6.Size = New System.Drawing.Size(200, 20)
        Me.Text6.TabIndex = 10
        Me.Text6.Text = "Text6"
        '
        'Text5
        '
        Me.Text5.Location = New System.Drawing.Point(88, 264)
        Me.Text5.Name = "Text5"
        Me.Text5.Size = New System.Drawing.Size(200, 20)
        Me.Text5.TabIndex = 9
        Me.Text5.Text = "Text5"
        '
        'Text4
        '
        Me.Text4.Location = New System.Drawing.Point(88, 232)
        Me.Text4.Name = "Text4"
        Me.Text4.Size = New System.Drawing.Size(200, 20)
        Me.Text4.TabIndex = 8
        Me.Text4.Text = "Text4"
        '
        'Label6
        '
        Me.Label6.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label6.Location = New System.Drawing.Point(16, 360)
        Me.Label6.Name = "Label6"
        Me.Label6.Size = New System.Drawing.Size(56, 24)
        Me.Label6.TabIndex = 13
        Me.Label6.Text = "Notes"
        Me.Label6.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label5
        '
        Me.Label5.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label5.Location = New System.Drawing.Point(16, 328)
        Me.Label5.Name = "Label5"
        Me.Label5.Size = New System.Drawing.Size(56, 24)
        Me.Label5.TabIndex = 12
        Me.Label5.Text = "Phone"
        Me.Label5.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label4
        '
        Me.Label4.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label4.Location = New System.Drawing.Point(16, 296)
        Me.Label4.Name = "Label4"
        Me.Label4.Size = New System.Drawing.Size(56, 24)
        Me.Label4.TabIndex = 11
        Me.Label4.Text = "Contact 2"
        Me.Label4.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label3
        '
        Me.Label3.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label3.Location = New System.Drawing.Point(16, 264)
        Me.Label3.Name = "Label3"
        Me.Label3.Size = New System.Drawing.Size(56, 24)
        Me.Label3.TabIndex = 10
        Me.Label3.Text = "Phone"
        Me.Label3.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label2
        '
        Me.Label2.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label2.Location = New System.Drawing.Point(16, 232)
        Me.Label2.Name = "Label2"
        Me.Label2.Size = New System.Drawing.Size(56, 24)
        Me.Label2.TabIndex = 9
        Me.Label2.Text = "Contact 1"
        Me.Label2.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label1
        '
        Me.Label1.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label1.Location = New System.Drawing.Point(16, 200)
        Me.Label1.Name = "Label1"
        Me.Label1.Size = New System.Drawing.Size(56, 24)
        Me.Label1.TabIndex = 8
        Me.Label1.Text = "Type"
        Me.Label1.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Text3
        '
        Me.Text3.Location = New System.Drawing.Point(128, 168)
        Me.Text3.Name = "Text3"
        Me.Text3.Size = New System.Drawing.Size(160, 20)
        Me.Text3.TabIndex = 6
        Me.Text3.Text = "Text3"
        '
        'Zip
        '
        Me.Zip.Location = New System.Drawing.Point(242, 136)
        Me.Zip.Name = "Zip"
        Me.Zip.Size = New System.Drawing.Size(109, 20)
        Me.Zip.TabIndex = 5
        Me.Zip.Text = "Zip"
        '
        'City
        '
        Me.City.Location = New System.Drawing.Point(16, 136)
        Me.City.Name = "City"
        Me.City.Size = New System.Drawing.Size(144, 20)
        Me.City.TabIndex = 3
        Me.City.Text = "City"
        '
        'Address_2
        '
        Me.Address_2.Location = New System.Drawing.Point(16, 96)
        Me.Address_2.Name = "Address_2"
        Me.Address_2.Size = New System.Drawing.Size(344, 20)
        Me.Address_2.TabIndex = 2
        Me.Address_2.Text = "Address_2"
        '
        'Address_1
        '
        Me.Address_1.Location = New System.Drawing.Point(16, 64)
        Me.Address_1.Name = "Address_1"
        Me.Address_1.Size = New System.Drawing.Size(344, 20)
        Me.Address_1.TabIndex = 1
        Me.Address_1.Text = "Address_1"
        '
        'Provider_Name
        '
        Me.Provider_Name.Location = New System.Drawing.Point(16, 32)
        Me.Provider_Name.Name = "Provider_Name"
        Me.Provider_Name.Size = New System.Drawing.Size(344, 20)
        Me.Provider_Name.TabIndex = 0
        Me.Provider_Name.Text = "Provider_Name"
        '
        'gInsert
        '
        Me.gInsert.Location = New System.Drawing.Point(8, 505)
        Me.gInsert.Name = "gInsert"
        Me.gInsert.Size = New System.Drawing.Size(104, 24)
        Me.gInsert.TabIndex = 9
        Me.gInsert.Text = "Insert"
        '
        'gEdit
        '
        Me.gEdit.Location = New System.Drawing.Point(156, 505)
        Me.gEdit.Name = "gEdit"
        Me.gEdit.Size = New System.Drawing.Size(104, 24)
        Me.gEdit.TabIndex = 10
        Me.gEdit.Text = "Edit"
        '
        'gDelete
        '
        Me.gDelete.Location = New System.Drawing.Point(304, 505)
        Me.gDelete.Name = "gDelete"
        Me.gDelete.Size = New System.Drawing.Size(104, 24)
        Me.gDelete.TabIndex = 11
        Me.gDelete.Text = "Delete"
        '
        'Providers
        '
        Me.AutoScaleBaseSize = New System.Drawing.Size(5, 13)
        Me.ClientSize = New System.Drawing.Size(792, 566)
        Me.Controls.Add(Me.gDelete)
        Me.Controls.Add(Me.gEdit)
        Me.Controls.Add(Me.gInsert)
        Me.Controls.Add(Me.GroupBox1)
        Me.Controls.Add(Me.DataGrid1)
        Me.Icon = CType(resources.GetObject("$this.Icon"), System.Drawing.Icon)
        Me.Name = "Providers"
        Me.Text = "Service Providers"
        Me.Controls.SetChildIndex(Me.DataGrid1, 0)
        Me.Controls.SetChildIndex(Me.GroupBox1, 0)
        Me.Controls.SetChildIndex(Me.gInsert, 0)
        Me.Controls.SetChildIndex(Me.gEdit, 0)
        Me.Controls.SetChildIndex(Me.gDelete, 0)
        Me.Controls.SetChildIndex(Me.btnOK, 0)
        Me.Controls.SetChildIndex(Me.btnCancel, 0)
        Me.Controls.SetChildIndex(Me.btnApply, 0)
        Me.Controls.SetChildIndex(Me.btnSpellChkr, 0)
        CType(Me.DataGrid1, System.ComponentModel.ISupportInitialize).EndInit()
        Me.GroupBox1.ResumeLayout(False)
        Me.GroupBox1.PerformLayout()
        Me.ResumeLayout(False)

    End Sub

#End Region

End Class
