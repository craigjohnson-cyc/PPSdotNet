<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class EventLog
    Inherits PPSmain.gForm

#Region " Windows Form Designer generated code "

    Public Sub New()
        MyBase.New()

        'This call is required by the Windows Form Designer.
        InitializeComponent()

        'Add any initialization after the InitializeComponent() call
        cusBehaviorEventLog = New cusBehaviorEventLog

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
    Friend WithEvents Text1 As HTextBox
    Friend WithEvents DataGrid1 As System.Windows.Forms.DataGrid
    Friend WithEvents Label1 As System.Windows.Forms.Label
    Friend WithEvents WriterCombo As System.Windows.Forms.ComboBox
    Friend WithEvents EventDate As System.Windows.Forms.DateTimePicker
    Friend WithEvents Label2 As System.Windows.Forms.Label
    Friend WithEvents Label3 As System.Windows.Forms.Label
    Friend WithEvents Label4 As System.Windows.Forms.Label
    Friend WithEvents Label5 As System.Windows.Forms.Label
    Friend WithEvents DiscCombo As System.Windows.Forms.ComboBox
    Friend WithEvents Edit1 As HTextBox
    Friend WithEvents DataGrid2 As System.Windows.Forms.DataGrid
    Friend WithEvents PictureBox1 As System.Windows.Forms.PictureBox
    Friend WithEvents g1Insert As System.Windows.Forms.Button
    Friend WithEvents g1Edit As System.Windows.Forms.Button
    Friend WithEvents g1Delete As System.Windows.Forms.Button
    Friend WithEvents Label6 As System.Windows.Forms.Label
    Friend WithEvents Label7 As System.Windows.Forms.Label
    Friend WithEvents Label8 As System.Windows.Forms.Label
    Friend WithEvents TimeIn As System.Windows.Forms.DateTimePicker
    Friend WithEvents TimeOut As System.Windows.Forms.DateTimePicker
    Friend WithEvents Label9 As System.Windows.Forms.Label
    Friend WithEvents Label10 As System.Windows.Forms.Label
    Friend WithEvents HTextBox4 As HTextBox
    Friend WithEvents g1Ok As System.Windows.Forms.Button
    Friend WithEvents g1Cancel As System.Windows.Forms.Button
    Friend WithEvents g2Cancel As System.Windows.Forms.Button
    Friend WithEvents g2Ok As System.Windows.Forms.Button
    Friend WithEvents g2Delete As System.Windows.Forms.Button
    Friend WithEvents g2Edit As System.Windows.Forms.Button
    Friend WithEvents g2Insert As System.Windows.Forms.Button
    Friend WithEvents CatCombo As System.Windows.Forms.ComboBox
    Friend WithEvents EntryMade As System.Windows.Forms.DateTimePicker
    Friend WithEvents g1Options As System.Windows.Forms.Button
    Friend WithEvents g1Custom As System.Windows.Forms.Button
    Friend WithEvents OpenFileDialog1 As System.Windows.Forms.OpenFileDialog
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()
        Me.Text1 = New PPSmain.HTextBox
        Me.DataGrid1 = New System.Windows.Forms.DataGrid
        Me.Label1 = New System.Windows.Forms.Label
        Me.WriterCombo = New System.Windows.Forms.ComboBox
        Me.EventDate = New System.Windows.Forms.DateTimePicker
        Me.Label2 = New System.Windows.Forms.Label
        Me.Label3 = New System.Windows.Forms.Label
        Me.Label4 = New System.Windows.Forms.Label
        Me.Label5 = New System.Windows.Forms.Label
        Me.DiscCombo = New System.Windows.Forms.ComboBox
        Me.Edit1 = New PPSmain.HTextBox
        Me.DataGrid2 = New System.Windows.Forms.DataGrid
        Me.PictureBox1 = New System.Windows.Forms.PictureBox
        Me.g1Insert = New System.Windows.Forms.Button
        Me.g1Edit = New System.Windows.Forms.Button
        Me.g1Delete = New System.Windows.Forms.Button
        Me.Label6 = New System.Windows.Forms.Label
        Me.Label7 = New System.Windows.Forms.Label
        Me.Label8 = New System.Windows.Forms.Label
        Me.TimeIn = New System.Windows.Forms.DateTimePicker
        Me.TimeOut = New System.Windows.Forms.DateTimePicker
        Me.Label9 = New System.Windows.Forms.Label
        Me.Label10 = New System.Windows.Forms.Label
        Me.HTextBox4 = New PPSmain.HTextBox
        Me.g1Ok = New System.Windows.Forms.Button
        Me.g1Cancel = New System.Windows.Forms.Button
        Me.g2Cancel = New System.Windows.Forms.Button
        Me.g2Ok = New System.Windows.Forms.Button
        Me.g2Delete = New System.Windows.Forms.Button
        Me.g2Edit = New System.Windows.Forms.Button
        Me.g2Insert = New System.Windows.Forms.Button
        Me.CatCombo = New System.Windows.Forms.ComboBox
        Me.EntryMade = New System.Windows.Forms.DateTimePicker
        Me.g1Options = New System.Windows.Forms.Button
        Me.g1Custom = New System.Windows.Forms.Button
        Me.OpenFileDialog1 = New System.Windows.Forms.OpenFileDialog
        CType(Me.DataGrid1, System.ComponentModel.ISupportInitialize).BeginInit()
        CType(Me.DataGrid2, System.ComponentModel.ISupportInitialize).BeginInit()
        CType(Me.PictureBox1, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.SuspendLayout()
        '
        'btnOK
        '
        Me.btnOK.TabIndex = 28
        '
        'btnCancel
        '
        Me.btnCancel.TabIndex = 29
        '
        'btnApply
        '
        Me.btnApply.TabIndex = 27
        '
        'btnSpellChkr
        '
        Me.btnSpellChkr.TabIndex = 26
        '
        'Text1
        '
        Me.Text1.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Text1.Location = New System.Drawing.Point(88, 154)
        Me.Text1.Name = "Text1"
        Me.Text1.Size = New System.Drawing.Size(560, 21)
        Me.Text1.TabIndex = 4
        Me.Text1.Text = "Text1"
        '
        'DataGrid1
        '
        Me.DataGrid1.BackgroundColor = System.Drawing.SystemColors.Control
        Me.DataGrid1.DataMember = ""
        Me.DataGrid1.HeaderForeColor = System.Drawing.SystemColors.ControlText
        Me.DataGrid1.Location = New System.Drawing.Point(4, 8)
        Me.DataGrid1.Name = "DataGrid1"
        Me.DataGrid1.Size = New System.Drawing.Size(785, 120)
        Me.DataGrid1.TabIndex = 5
        '
        'Label1
        '
        Me.Label1.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label1.Location = New System.Drawing.Point(8, 152)
        Me.Label1.Name = "Label1"
        Me.Label1.Size = New System.Drawing.Size(72, 24)
        Me.Label1.TabIndex = 6
        Me.Label1.Text = "Event"
        Me.Label1.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'WriterCombo
        '
        Me.WriterCombo.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.WriterCombo.FormattingEnabled = True
        Me.WriterCombo.Location = New System.Drawing.Point(88, 180)
        Me.WriterCombo.Name = "WriterCombo"
        Me.WriterCombo.Size = New System.Drawing.Size(240, 23)
        Me.WriterCombo.TabIndex = 5
        Me.WriterCombo.Text = "WriterCombo"
        '
        'EventDate
        '
        Me.EventDate.Format = System.Windows.Forms.DateTimePickerFormat.[Short]
        Me.EventDate.Location = New System.Drawing.Point(88, 234)
        Me.EventDate.Name = "EventDate"
        Me.EventDate.Size = New System.Drawing.Size(112, 20)
        Me.EventDate.TabIndex = 8
        '
        'Label2
        '
        Me.Label2.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label2.Location = New System.Drawing.Point(8, 178)
        Me.Label2.Name = "Label2"
        Me.Label2.Size = New System.Drawing.Size(72, 24)
        Me.Label2.TabIndex = 9
        Me.Label2.Text = "Writer"
        Me.Label2.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label3
        '
        Me.Label3.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label3.Location = New System.Drawing.Point(8, 206)
        Me.Label3.Name = "Label3"
        Me.Label3.Size = New System.Drawing.Size(72, 24)
        Me.Label3.TabIndex = 10
        Me.Label3.Text = "Discipline"
        Me.Label3.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label4
        '
        Me.Label4.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label4.Location = New System.Drawing.Point(8, 232)
        Me.Label4.Name = "Label4"
        Me.Label4.Size = New System.Drawing.Size(72, 24)
        Me.Label4.TabIndex = 11
        Me.Label4.Text = "Date"
        Me.Label4.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label5
        '
        Me.Label5.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label5.Location = New System.Drawing.Point(8, 264)
        Me.Label5.Name = "Label5"
        Me.Label5.Size = New System.Drawing.Size(72, 24)
        Me.Label5.TabIndex = 12
        Me.Label5.Text = "Description"
        Me.Label5.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'DiscCombo
        '
        Me.DiscCombo.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.DiscCombo.FormattingEnabled = True
        Me.DiscCombo.Location = New System.Drawing.Point(88, 207)
        Me.DiscCombo.Name = "DiscCombo"
        Me.DiscCombo.Size = New System.Drawing.Size(240, 23)
        Me.DiscCombo.TabIndex = 6
        Me.DiscCombo.Text = "DiscCombo"
        '
        'Edit1
        '
        Me.Edit1.AcceptsReturn = True
        Me.Edit1.AcceptsTab = True
        Me.Edit1.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Edit1.Location = New System.Drawing.Point(32, 288)
        Me.Edit1.Multiline = True
        Me.Edit1.Name = "Edit1"
        Me.Edit1.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.Edit1.Size = New System.Drawing.Size(728, 80)
        Me.Edit1.TabIndex = 13
        Me.Edit1.Text = "Edit1"
        '
        'DataGrid2
        '
        Me.DataGrid2.BackgroundColor = System.Drawing.SystemColors.Control
        Me.DataGrid2.DataMember = ""
        Me.DataGrid2.HeaderForeColor = System.Drawing.SystemColors.ControlText
        Me.DataGrid2.Location = New System.Drawing.Point(8, 376)
        Me.DataGrid2.Name = "DataGrid2"
        Me.DataGrid2.Size = New System.Drawing.Size(300, 144)
        Me.DataGrid2.TabIndex = 15
        '
        'PictureBox1
        '
        Me.PictureBox1.Location = New System.Drawing.Point(320, 376)
        Me.PictureBox1.Name = "PictureBox1"
        Me.PictureBox1.Size = New System.Drawing.Size(248, 144)
        Me.PictureBox1.SizeMode = System.Windows.Forms.PictureBoxSizeMode.StretchImage
        Me.PictureBox1.TabIndex = 16
        Me.PictureBox1.TabStop = False
        '
        'g1Insert
        '
        Me.g1Insert.Location = New System.Drawing.Point(0, 128)
        Me.g1Insert.Name = "g1Insert"
        Me.g1Insert.Size = New System.Drawing.Size(72, 24)
        Me.g1Insert.TabIndex = 14
        Me.g1Insert.Text = "Insert"
        '
        'g1Edit
        '
        Me.g1Edit.Location = New System.Drawing.Point(72, 128)
        Me.g1Edit.Name = "g1Edit"
        Me.g1Edit.Size = New System.Drawing.Size(72, 24)
        Me.g1Edit.TabIndex = 15
        Me.g1Edit.Text = "Edit"
        '
        'g1Delete
        '
        Me.g1Delete.Location = New System.Drawing.Point(144, 128)
        Me.g1Delete.Name = "g1Delete"
        Me.g1Delete.Size = New System.Drawing.Size(72, 24)
        Me.g1Delete.TabIndex = 16
        Me.g1Delete.Text = "Delete"
        '
        'Label6
        '
        Me.Label6.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label6.Location = New System.Drawing.Point(361, 206)
        Me.Label6.Name = "Label6"
        Me.Label6.Size = New System.Drawing.Size(72, 24)
        Me.Label6.TabIndex = 23
        Me.Label6.Text = "Category"
        Me.Label6.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label7
        '
        Me.Label7.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label7.Location = New System.Drawing.Point(216, 232)
        Me.Label7.Name = "Label7"
        Me.Label7.Size = New System.Drawing.Size(72, 24)
        Me.Label7.TabIndex = 24
        Me.Label7.Text = "Time"
        Me.Label7.TextAlign = System.Drawing.ContentAlignment.MiddleRight
        '
        'Label8
        '
        Me.Label8.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label8.Location = New System.Drawing.Point(216, 264)
        Me.Label8.Name = "Label8"
        Me.Label8.Size = New System.Drawing.Size(72, 24)
        Me.Label8.TabIndex = 25
        Me.Label8.Text = "Time Out"
        Me.Label8.TextAlign = System.Drawing.ContentAlignment.MiddleRight
        '
        'TimeIn
        '
        Me.TimeIn.Format = System.Windows.Forms.DateTimePickerFormat.Time
        Me.TimeIn.Location = New System.Drawing.Point(296, 234)
        Me.TimeIn.Name = "TimeIn"
        Me.TimeIn.ShowUpDown = True
        Me.TimeIn.Size = New System.Drawing.Size(96, 20)
        Me.TimeIn.TabIndex = 9
        '
        'TimeOut
        '
        Me.TimeOut.Format = System.Windows.Forms.DateTimePickerFormat.Time
        Me.TimeOut.Location = New System.Drawing.Point(296, 266)
        Me.TimeOut.Name = "TimeOut"
        Me.TimeOut.ShowUpDown = True
        Me.TimeOut.Size = New System.Drawing.Size(96, 20)
        Me.TimeOut.TabIndex = 11
        '
        'Label9
        '
        Me.Label9.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label9.Location = New System.Drawing.Point(408, 232)
        Me.Label9.Name = "Label9"
        Me.Label9.Size = New System.Drawing.Size(72, 24)
        Me.Label9.TabIndex = 28
        Me.Label9.Text = "Entry Made"
        Me.Label9.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'Label10
        '
        Me.Label10.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Label10.Location = New System.Drawing.Point(432, 264)
        Me.Label10.Name = "Label10"
        Me.Label10.Size = New System.Drawing.Size(48, 24)
        Me.Label10.TabIndex = 29
        Me.Label10.Text = "Units"
        Me.Label10.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'HTextBox4
        '
        Me.HTextBox4.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.HTextBox4.Location = New System.Drawing.Point(496, 266)
        Me.HTextBox4.Name = "HTextBox4"
        Me.HTextBox4.Size = New System.Drawing.Size(88, 21)
        Me.HTextBox4.TabIndex = 12
        Me.HTextBox4.Text = "HTextBox4"
        '
        'g1Ok
        '
        Me.g1Ok.Location = New System.Drawing.Point(216, 128)
        Me.g1Ok.Name = "g1Ok"
        Me.g1Ok.Size = New System.Drawing.Size(72, 24)
        Me.g1Ok.TabIndex = 17
        Me.g1Ok.Text = "OK"
        '
        'g1Cancel
        '
        Me.g1Cancel.Location = New System.Drawing.Point(288, 128)
        Me.g1Cancel.Name = "g1Cancel"
        Me.g1Cancel.Size = New System.Drawing.Size(72, 24)
        Me.g1Cancel.TabIndex = 18
        Me.g1Cancel.Text = "Cancel"
        '
        'g2Cancel
        '
        Me.g2Cancel.Location = New System.Drawing.Point(296, 520)
        Me.g2Cancel.Name = "g2Cancel"
        Me.g2Cancel.Size = New System.Drawing.Size(72, 24)
        Me.g2Cancel.TabIndex = 25
        Me.g2Cancel.Text = "Cancel"
        '
        'g2Ok
        '
        Me.g2Ok.Location = New System.Drawing.Point(224, 520)
        Me.g2Ok.Name = "g2Ok"
        Me.g2Ok.Size = New System.Drawing.Size(72, 24)
        Me.g2Ok.TabIndex = 24
        Me.g2Ok.Text = "OK"
        '
        'g2Delete
        '
        Me.g2Delete.Location = New System.Drawing.Point(152, 520)
        Me.g2Delete.Name = "g2Delete"
        Me.g2Delete.Size = New System.Drawing.Size(72, 24)
        Me.g2Delete.TabIndex = 23
        Me.g2Delete.Text = "Delete"
        '
        'g2Edit
        '
        Me.g2Edit.Location = New System.Drawing.Point(80, 520)
        Me.g2Edit.Name = "g2Edit"
        Me.g2Edit.Size = New System.Drawing.Size(72, 24)
        Me.g2Edit.TabIndex = 22
        Me.g2Edit.Text = "Edit"
        '
        'g2Insert
        '
        Me.g2Insert.Location = New System.Drawing.Point(8, 520)
        Me.g2Insert.Name = "g2Insert"
        Me.g2Insert.Size = New System.Drawing.Size(72, 24)
        Me.g2Insert.TabIndex = 21
        Me.g2Insert.Text = "Insert"
        '
        'CatCombo
        '
        Me.CatCombo.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.CatCombo.FormattingEnabled = True
        Me.CatCombo.Location = New System.Drawing.Point(448, 207)
        Me.CatCombo.Name = "CatCombo"
        Me.CatCombo.Size = New System.Drawing.Size(240, 23)
        Me.CatCombo.TabIndex = 7
        Me.CatCombo.Text = "CatCombo"
        '
        'EntryMade
        '
        Me.EntryMade.Format = System.Windows.Forms.DateTimePickerFormat.[Short]
        Me.EntryMade.Location = New System.Drawing.Point(496, 234)
        Me.EntryMade.Name = "EntryMade"
        Me.EntryMade.Size = New System.Drawing.Size(112, 20)
        Me.EntryMade.TabIndex = 10
        '
        'g1Options
        '
        Me.g1Options.Location = New System.Drawing.Point(360, 128)
        Me.g1Options.Name = "g1Options"
        Me.g1Options.Size = New System.Drawing.Size(72, 24)
        Me.g1Options.TabIndex = 19
        Me.g1Options.Text = "View"
        '
        'g1Custom
        '
        Me.g1Custom.Location = New System.Drawing.Point(432, 128)
        Me.g1Custom.Name = "g1Custom"
        Me.g1Custom.Size = New System.Drawing.Size(72, 24)
        Me.g1Custom.TabIndex = 20
        Me.g1Custom.Text = "Report"
        '
        'EventLog
        '
        Me.AutoScaleBaseSize = New System.Drawing.Size(5, 13)
        Me.ClientSize = New System.Drawing.Size(794, 568)
        Me.Controls.Add(Me.g1Custom)
        Me.Controls.Add(Me.g1Options)
        Me.Controls.Add(Me.EntryMade)
        Me.Controls.Add(Me.CatCombo)
        Me.Controls.Add(Me.g2Cancel)
        Me.Controls.Add(Me.g2Ok)
        Me.Controls.Add(Me.g2Delete)
        Me.Controls.Add(Me.g2Edit)
        Me.Controls.Add(Me.g2Insert)
        Me.Controls.Add(Me.g1Cancel)
        Me.Controls.Add(Me.g1Ok)
        Me.Controls.Add(Me.HTextBox4)
        Me.Controls.Add(Me.Label10)
        Me.Controls.Add(Me.Label9)
        Me.Controls.Add(Me.TimeOut)
        Me.Controls.Add(Me.TimeIn)
        Me.Controls.Add(Me.Label8)
        Me.Controls.Add(Me.Label7)
        Me.Controls.Add(Me.Label6)
        Me.Controls.Add(Me.g1Delete)
        Me.Controls.Add(Me.g1Edit)
        Me.Controls.Add(Me.g1Insert)
        Me.Controls.Add(Me.PictureBox1)
        Me.Controls.Add(Me.DataGrid2)
        Me.Controls.Add(Me.Edit1)
        Me.Controls.Add(Me.DiscCombo)
        Me.Controls.Add(Me.Label5)
        Me.Controls.Add(Me.Label4)
        Me.Controls.Add(Me.Label3)
        Me.Controls.Add(Me.Label2)
        Me.Controls.Add(Me.EventDate)
        Me.Controls.Add(Me.WriterCombo)
        Me.Controls.Add(Me.Label1)
        Me.Controls.Add(Me.DataGrid1)
        Me.Controls.Add(Me.Text1)
        Me.Name = "EventLog"
        Me.Text = "EventLog"
        Me.Controls.SetChildIndex(Me.Text1, 0)
        Me.Controls.SetChildIndex(Me.DataGrid1, 0)
        Me.Controls.SetChildIndex(Me.Label1, 0)
        Me.Controls.SetChildIndex(Me.WriterCombo, 0)
        Me.Controls.SetChildIndex(Me.EventDate, 0)
        Me.Controls.SetChildIndex(Me.btnOK, 0)
        Me.Controls.SetChildIndex(Me.btnCancel, 0)
        Me.Controls.SetChildIndex(Me.btnApply, 0)
        Me.Controls.SetChildIndex(Me.btnSpellChkr, 0)
        Me.Controls.SetChildIndex(Me.Label2, 0)
        Me.Controls.SetChildIndex(Me.Label3, 0)
        Me.Controls.SetChildIndex(Me.Label4, 0)
        Me.Controls.SetChildIndex(Me.Label5, 0)
        Me.Controls.SetChildIndex(Me.DiscCombo, 0)
        Me.Controls.SetChildIndex(Me.Edit1, 0)
        Me.Controls.SetChildIndex(Me.DataGrid2, 0)
        Me.Controls.SetChildIndex(Me.PictureBox1, 0)
        Me.Controls.SetChildIndex(Me.g1Insert, 0)
        Me.Controls.SetChildIndex(Me.g1Edit, 0)
        Me.Controls.SetChildIndex(Me.g1Delete, 0)
        Me.Controls.SetChildIndex(Me.Label6, 0)
        Me.Controls.SetChildIndex(Me.Label7, 0)
        Me.Controls.SetChildIndex(Me.Label8, 0)
        Me.Controls.SetChildIndex(Me.TimeIn, 0)
        Me.Controls.SetChildIndex(Me.TimeOut, 0)
        Me.Controls.SetChildIndex(Me.Label9, 0)
        Me.Controls.SetChildIndex(Me.Label10, 0)
        Me.Controls.SetChildIndex(Me.HTextBox4, 0)
        Me.Controls.SetChildIndex(Me.g1Ok, 0)
        Me.Controls.SetChildIndex(Me.g1Cancel, 0)
        Me.Controls.SetChildIndex(Me.g2Insert, 0)
        Me.Controls.SetChildIndex(Me.g2Edit, 0)
        Me.Controls.SetChildIndex(Me.g2Delete, 0)
        Me.Controls.SetChildIndex(Me.g2Ok, 0)
        Me.Controls.SetChildIndex(Me.g2Cancel, 0)
        Me.Controls.SetChildIndex(Me.CatCombo, 0)
        Me.Controls.SetChildIndex(Me.EntryMade, 0)
        Me.Controls.SetChildIndex(Me.g1Options, 0)
        Me.Controls.SetChildIndex(Me.g1Custom, 0)
        CType(Me.DataGrid1, System.ComponentModel.ISupportInitialize).EndInit()
        CType(Me.DataGrid2, System.ComponentModel.ISupportInitialize).EndInit()
        CType(Me.PictureBox1, System.ComponentModel.ISupportInitialize).EndInit()
        Me.ResumeLayout(False)
        Me.PerformLayout()

    End Sub

#End Region

End Class
