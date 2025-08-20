Imports System
Imports System.Drawing
Imports System.Diagnostics
Imports System.Windows.Forms


'Namespace Microsoft.Msdn.Article.DataGridColumnStyles.DownloadManager
    _

Public Class DataGridComboBoxColumn
    Inherits DataGridColumnStyle

    Private m_comboBox As ComboBox
    Private m_previouslyEditedCellRow As Integer
    Private m_padding As DataGridColumnStylePadding


    Public Sub New()

        m_comboBox = New ComboBox
        m_comboBox.DropDownStyle = ComboBoxStyle.DropDownList
        m_comboBox.Visible = False
        AddHandler m_comboBox.SizeChanged, AddressOf ComboBox_SizeChanged
        AddHandler m_comboBox.SelectedIndexChanged, AddressOf ComboBox_SelectedIndexChanged
        AddHandler m_comboBox.SelectedValueChanged, AddressOf ComboBox_SelectedTextChanged
        Me.ControlSize = m_comboBox.Size
        'Me.Padding = New DataGridColumnStylePadding(4, 8, 4, 8)
        Me.Padding = New DataGridColumnStylePadding(2, 8, 2, 8)
        Me.Width = Me.GetPreferredSize(Nothing, Nothing).Width

        'm_comboBox.Items.Add("")
        'm_comboBox.Items.Add("Albany, NY")
        'm_comboBox.Items.Add("St. Louis, MO")

        'm_comboBox.SelectedIndex = 0
    End Sub 'New 


    Public ReadOnly Property ComboBox() As ComboBox
        Get
            Return m_comboBox
        End Get
    End Property

    Public Property Padding() As DataGridColumnStylePadding
        Get
            Return m_padding
        End Get
        Set(ByVal Value As DataGridColumnStylePadding)
            m_padding = Value
        End Set
    End Property

    Public Property ControlSize() As Size
        Get
            Return m_comboBox.Size
        End Get
        Set(ByVal Value As Size)
            m_comboBox.Size = Value
        End Set
    End Property

    Protected Overrides Sub Abort(ByVal rowNum As Integer)

        ' reset combobox
        m_comboBox.Visible = False
    End Sub 'Abort


    Protected Overloads Overrides Sub Edit(ByVal [source] As CurrencyManager, ByVal rowNum As Integer, ByVal bounds As Rectangle, ByVal [readOnly] As Boolean, ByVal instantText As String, ByVal cellIsVisible As Boolean)

        'Debug.WriteLine("ComboBox Edit")

        ' get cursor coordinates
        If Me.DataGridTableStyle.DataGrid.ReadOnly = False Then
            Dim p As Point = Me.DataGridTableStyle.DataGrid.PointToClient(Cursor.Position)

            ' get control bounds
            Dim controlBounds As Rectangle = Me.GetControlBounds(bounds)

            ' get cursor bounds
            Dim cursorBounds As New Rectangle(p.X, p.Y, 1, 1)

            'm_comboBox.SelectedIndex = Me.GetColumnValueAtRow([source], rowNum)

            Dim selectedItem As String = IIf(Me.GetColumnValueAtRow([source], rowNum).Equals(System.DBNull.Value), "", Me.GetColumnValueAtRow([source], rowNum))

            Dim zz As Integer
            For zz = 0 To m_comboBox.Items.Count - 1
                If selectedItem = m_comboBox.Items(zz) Then
                    m_comboBox.SelectedIndex = zz
                    Exit For
                End If
            Next


            'Debug.WriteLine(("SelectedItem: " + m_comboBox.SelectedIndex))
            m_comboBox.Location = New Point(controlBounds.X, controlBounds.Y)
            m_comboBox.Visible = True

            If cursorBounds.IntersectsWith(controlBounds) Then
                m_comboBox.DroppedDown = True
            End If

            m_previouslyEditedCellRow = rowNum
        End If
    End Sub 'Edit


    Protected Overrides Function Commit(ByVal dataSource As CurrencyManager, ByVal rowNum As Integer) As Boolean
        If Not DataReload Then
            If m_previouslyEditedCellRow = rowNum Then
                Me.SetColumnValueAtRow(dataSource, rowNum, m_comboBox.Text) 'SelectedText) '.SelectedIndex)
            End If

            m_comboBox.Visible = False
        End If
        Return True
    End Function 'Commit


    Protected Overrides Sub SetDataGridInColumn(ByVal value As DataGrid)

        MyBase.SetDataGridInColumn(value)

        If Not value.Controls.Contains(m_comboBox) Then
            value.Controls.Add(m_comboBox)
        End If
    End Sub 'SetDataGridInColumn


    Protected Overloads Overrides Sub Paint(ByVal g As System.Drawing.Graphics, ByVal bounds As System.Drawing.Rectangle, ByVal [source] As CurrencyManager, ByVal rowNum As Integer, ByVal backBrush As System.Drawing.Brush, ByVal foreBrush As System.Drawing.Brush, ByVal alignToRight As Boolean)

        g.FillRectangle(New SolidBrush(Color.White), bounds)

        Dim sf As New StringFormat
        sf.Alignment = StringAlignment.Near
        sf.LineAlignment = StringAlignment.Center

        Dim controlBounds As Rectangle = Me.GetControlBounds(bounds)

        Dim selectedItem As String = IIf(Me.GetColumnValueAtRow([source], rowNum).Equals(System.DBNull.Value), "", Me.GetColumnValueAtRow([source], rowNum))

        'Dim colValue As Integer = -1
        'Dim zz As Integer
        'For zz = 0 To m_comboBox.Items.Count - 1
        'If selectedItem = m_comboBox.Items(zz) Then
        'colValue = zz
        'Exit For
        'End If
        'Next

        Dim textRegionF As New RectangleF(controlBounds.X + 1, controlBounds.Y + 4, controlBounds.Width - 3, CInt(g.MeasureString(selectedItem, m_comboBox.Font).Height))

        g.DrawString(selectedItem, m_comboBox.Font, foreBrush, textRegionF)

        ControlPaint.DrawBorder3D(g, controlBounds, Border3DStyle.Sunken)

        Dim buttonBounds As Rectangle = controlBounds
        buttonBounds.Inflate(-2, -2)

        ControlPaint.DrawComboButton(g, buttonBounds.X + (controlBounds.Width - 20), buttonBounds.Y, 16, 17, ButtonState.Normal)
    End Sub 'Paint

    Private Sub ComboBox_SizeChanged(ByVal sender As Object, ByVal e As EventArgs)

        Me.ControlSize = m_comboBox.Size
        Me.Width = Me.GetPreferredSize(Nothing, Nothing).Width
        Me.Invalidate()
    End Sub 'ComboBox_SizeChanged

    Private Sub ComboBox_SelectedIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs)
        Dim type As String
        type = m_comboBox.Text
        Try
            'NCPComponentLibForm
            NCPComponentLibForm.ShowInterventionsFields(type)
        Catch ex As Exception

        End Try
    End Sub
    Private Sub ComboBox_SelectedTextChanged(ByVal sender As Object, ByVal e As System.EventArgs)
        Dim type As String
        type = m_comboBox.Text
        Try
            'NCPComponentLibForm
            NCPComponentLibForm.ShowInterventionsFields(type)
        Catch ex As Exception

        End Try
    End Sub
    Private Function GetControlBounds(ByVal cellBounds As Rectangle) As Rectangle

        Dim controlBounds As New Rectangle(cellBounds.X + Me.Padding.Left, cellBounds.Y + Me.Padding.Top, Me.ControlSize.Width, Me.ControlSize.Height)

        Return controlBounds
    End Function 'GetControlBounds

    Protected Overrides Function GetMinimumHeight() As Integer '
        Return GetPreferredHeight(Nothing, Nothing)
    End Function 'GetMinimumHeight


    Protected Overrides Function GetPreferredHeight(ByVal g As System.Drawing.Graphics, ByVal value As Object) As Integer
        Return Me.ControlSize.Height + Me.Padding.Top + Me.Padding.Bottom
    End Function 'GetPreferredHeight

    Protected Overrides Function GetPreferredSize(ByVal g As System.Drawing.Graphics, ByVal value As Object) As System.Drawing.Size

        Dim width As Integer = Me.ControlSize.Width + Me.Padding.Left + Me.Padding.Right
        Dim height As Integer = Me.ControlSize.Height + Me.Padding.Top + Me.Padding.Bottom

        Return New Size(width, height)
    End Function 'GetPreferredSize


    Protected Overloads Overrides Sub Paint(ByVal g As System.Drawing.Graphics, ByVal bounds As System.Drawing.Rectangle, ByVal [source] As CurrencyManager, ByVal rowNum As Integer)
        Me.Paint(g, bounds, [source], rowNum, False)
    End Sub 'Paint


    Protected Overloads Overrides Sub Paint(ByVal g As System.Drawing.Graphics, ByVal bounds As System.Drawing.Rectangle, ByVal [source] As CurrencyManager, ByVal rowNum As Integer, ByVal alignToRight As Boolean)
        Me.Paint(g, bounds, [source], rowNum, Brushes.White, Brushes.Black, False)
    End Sub 'Paint
End Class 'DataGridComboBoxColumn 
'End Namespace 'Microsoft.Msdn.Article.DataGridColumnStyles.DownloadManager '


'Imports Microsoft.VisualBasic
'Imports System
'Imports System.ComponentModel
'Imports System.Data
'Imports System.Data.Common
'Imports System.Data.OleDb
'Imports System.Drawing
'Imports System.Windows.Forms
''Namespace ISControls
''    Namespace CustomControls
''        Namespace DataGrids
''            Namespace DataGridTextBoxCombo
'Public Class NoKeyUpCombo
'    Inherits ComboBox
'    Private WM_KEYUP As Integer = &H101


'    Protected Overrides Sub WndProc(ByRef m As System.Windows.Forms.Message)
'        If m.Msg = WM_KEYUP Then
'            'ignore keyup to avoid problem with tabbing & dropdownlist;
'            Return
'        End If
'        MyBase.WndProc(m)
'    End Sub 'WndProc
'End Class 'NoKeyUpCombo
'' Step 1. Derive a custom column style from DataGridTextBoxColumn
''    a) add a ComboBox member
''  b) track when the combobox has focus in Enter and Leave events
''  c) override Edit to allow the ComboBox to replace the TextBox
''  d) override Commit to save the changed data
'Public Class DataGridComboBoxColumn
'    Inherits DataGridTextBoxColumn
'    Public ColumnComboBox As NoKeyUpCombo
'    Private _source As System.Windows.Forms.CurrencyManager
'    Private _rowNum As Integer
'    Private _isEditing As Boolean
'    Public Shared _RowCount As Integer


'    Public Sub New()
'        _source = Nothing
'        _isEditing = False
'        _RowCount = -1

'        ColumnComboBox = New NoKeyUpCombo
'        ColumnComboBox.DropDownStyle = ComboBoxStyle.DropDownList

'        AddHandler ColumnComboBox.Leave, AddressOf LeaveComboBox
'        AddHandler ColumnComboBox.SelectionChangeCommitted, AddressOf ComboStartEditing
'    End Sub 'New

'    Private Sub HandleScroll(ByVal sender As Object, ByVal e As EventArgs)
'        If ColumnComboBox.Visible Then
'            ColumnComboBox.Hide()
'        End If
'    End Sub 'HandleScroll

'    Private Sub ComboStartEditing(ByVal sender As Object, ByVal e As EventArgs)
'        _isEditing = True
'        MyBase.ColumnStartedEditing(sender)
'    End Sub 'ComboMadeCurrent


'    Private Sub LeaveComboBox(ByVal sender As Object, ByVal e As EventArgs)
'        If _isEditing Then
'            SetColumnValueAtRow(_source, _rowNum, ColumnComboBox.Text)
'            _isEditing = False
'            Invalidate()

'        End If
'        ColumnComboBox.Hide()
'        AddHandler Me.DataGridTableStyle.DataGrid.Scroll, New EventHandler(AddressOf HandleScroll)
'    End Sub 'LeaveComboBox


'    Protected Overloads Overrides Sub Edit(ByVal [source] As System.Windows.Forms.CurrencyManager, ByVal rowNum As Integer, ByVal bounds As System.Drawing.Rectangle, ByVal [readOnly] As Boolean, ByVal instantText As String, ByVal cellIsVisible As Boolean)

'        MyBase.Edit([source], rowNum, bounds, [readOnly], instantText, cellIsVisible)

'        _rowNum = rowNum
'        _source = [source]

'        ColumnComboBox.Parent = Me.TextBox.Parent
'        ColumnComboBox.Location = Me.TextBox.Location
'        ColumnComboBox.Size = New Size(Me.TextBox.Size.Width, ColumnComboBox.Size.Height)
'        ColumnComboBox.SelectedIndex = ColumnComboBox.FindStringExact(Me.TextBox.Text)
'        ColumnComboBox.Text = Me.TextBox.Text
'        Me.TextBox.Visible = False
'        ColumnComboBox.Visible = True
'        AddHandler Me.DataGridTableStyle.DataGrid.Scroll, AddressOf HandleScroll

'        ColumnComboBox.BringToFront()
'        ColumnComboBox.Focus()
'    End Sub 'Edit


'    Protected Overrides Function Commit(ByVal dataSource As System.Windows.Forms.CurrencyManager, ByVal rowNum As Integer) As Boolean

'        If _isEditing Then
'            _isEditing = False
'            SetColumnValueAtRow(dataSource, rowNum, ColumnComboBox.Text)
'        End If
'        Return True
'    End Function 'Commit


'    Protected Overrides Sub ConcedeFocus()
'        Console.WriteLine("ConcedeFocus")
'        MyBase.ConcedeFocus()
'    End Sub 'ConcedeFocus

'    Protected Overrides Function GetColumnValueAtRow(ByVal [source] As System.Windows.Forms.CurrencyManager, ByVal rowNum As Integer) As Object

'        Dim s As Object = MyBase.GetColumnValueAtRow([source], rowNum)
'        Dim dv As DataView = New System.Data.DataView(CType(Me.ColumnComboBox.DataSource, DataView).Table)
'        Dim rowCount As Integer = dv.Count
'        Dim i As Integer = 0
'        Dim s1 As Object

'        'if things are slow, you could order your dataview
'        '& use binary search instead of this linear one
'        While i < rowCount
'            s1 = dv(i)(Me.ColumnComboBox.ValueMember)
'            If (Not s1 Is DBNull.Value) AndAlso _
'                (Not s Is DBNull.Value) AndAlso _
'                        s = s1 Then
'                Exit While
'            End If
'            i = i + 1
'        End While

'        If i < rowCount Then
'            Return dv(i)(Me.ColumnComboBox.DisplayMember)
'        End If
'        Return System.DBNull.Value
'    End Function 'GetColumnValueAtRow


'    Protected Overrides Sub SetColumnValueAtRow(ByVal [source] As System.Windows.Forms.CurrencyManager, ByVal rowNum As Integer, ByVal value As Object)
'        Dim s As Object = value

'        Dim dv As DataView = CType(Me.ColumnComboBox.DataSource, DataView)
'        Dim rowCount As Integer = dv.Count
'        Dim i As Integer = 0
'        Dim s1 As Object

'        'if things are slow, you could order your dataview
'        '& use binary search instead of this linear one
'        While i < rowCount
'            s1 = dv(i)(Me.ColumnComboBox.DisplayMember)
'            If (Not s1 Is DBNull.Value) AndAlso _
'                        s = s1 Then
'                Exit While
'            End If
'            i = i + 1
'        End While
'        If i < rowCount Then
'            s = dv(i)(Me.ColumnComboBox.ValueMember)
'        Else
'            s = DBNull.Value
'        End If
'        MyBase.SetColumnValueAtRow([source], rowNum, s)
'    End Sub 'SetColumnValueAtRow 


'End Class 'DataGridComboBoxColumn


''            End Namespace

''        End Namespace
''    End Namespace
''End Namespace