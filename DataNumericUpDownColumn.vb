Imports System
Imports System.Data
Imports System.Windows.Forms
Imports System.Drawing
Imports System.ComponentModel
Public Class DataGridNumericUpDown
    Inherits NumericUpDown

    Private WM_KEYUP As Integer = &H101

    Protected Overrides Sub WndProc(ByRef m As System.Windows.Forms.Message)
        If m.Msg = WM_KEYUP Then
            Return
        End If
        MyBase.WndProc(m)
    End Sub

End Class

Public Class CGridNumericUpDownStyle
    Inherits DataGridColumnStyle

    Friend nudNumericUpDown As New DataGridNumericUpDown
    Friend Formatter As String = String.Empty
    Private isEditing As Boolean

    Public Sub New(ByVal MappingName As String)
        MyBase.New()
        Me.nudNumericUpDown.Visible = False
        Me.MappingName = MappingName
        Me.NullText = "0"
        Me.nudNumericUpDown.InterceptArrowKeys = True
        Me.nudNumericUpDown.ThousandsSeparator = True
        Me.nudNumericUpDown.Hexadecimal = False

        AddHandler Me.nudNumericUpDown.Leave, AddressOf HideControl

    End Sub

    Public Sub New(ByVal MappingName As String, _
                   ByVal Width As Integer, _
                   ByVal HeaderText As String, _
                   ByVal Minimum As Decimal, _
                   ByVal Maximum As Decimal, _
                   ByVal DecimalPlaces As Integer, _
                   ByVal Increment As Decimal, _
                   ByVal UpDownAlignment As LeftRightAlignment, _
                   ByVal NullValue As Decimal, _
                   ByVal Formatter As String)

        Me.New(MappingName)
        Me.Width = Width
        Me.HeaderText = HeaderText
        Me.nudNumericUpDown.DecimalPlaces = DecimalPlaces
        Me.nudNumericUpDown.Increment = Increment
        Me.nudNumericUpDown.Maximum = Maximum
        Me.nudNumericUpDown.Minimum = Minimum
        Me.nudNumericUpDown.UpDownAlign = UpDownAlignment
        Me.NullText = NullValue.ToString(Formatter)
        Me.Formatter = Formatter
    End Sub

    Protected Overrides Sub Abort(ByVal rowNum As Integer)
        isEditing = False
        RemoveHandler nudNumericUpDown.ValueChanged, AddressOf NumericUpDownValueChanged
        Invalidate()
    End Sub

    Protected Overrides Function Commit(ByVal dataSource As CurrencyManager, _
                                        ByVal rowNum As Integer) As Boolean

        Me.nudNumericUpDown.Bounds = Rectangle.Empty

        RemoveHandler Me.nudNumericUpDown.ValueChanged, AddressOf NumericUpDownValueChanged

        If Not isEditing Then
            Return True
        End If
        isEditing = False

        Dim value As Decimal = Me.nudNumericUpDown.Value
        If value = Decimal.Parse(Me.NullText) Then
            SetColumnValueAtRow(dataSource, rowNum, System.DBNull.Value)
        Else
            SetColumnValueAtRow(dataSource, rowNum, value)
        End If

        Invalidate()

        Return True

    End Function

    Protected Overloads Overrides Sub Edit(ByVal [source] As CurrencyManager, _
                                           ByVal rowNum As Integer, _
                                           ByVal bounds As Rectangle, _
                                           ByVal [readOnly] As Boolean, _
                                           ByVal instantText As String, _
                                           ByVal cellIsVisible As Boolean)

        RemoveHandler Me.nudNumericUpDown.ValueChanged, AddressOf NumericUpDownValueChanged

        Dim value As Decimal
        If IsDBNull(GetColumnValueAtRow([source], rowNum)) Then
            value = Decimal.Parse(Me.NullText)
        Else
            value = CDec(GetColumnValueAtRow([source], rowNum))
        End If

        If cellIsVisible Then
            Me.nudNumericUpDown.Bounds = New Rectangle _
            (bounds.X + 2, bounds.Y + 2, bounds.Width - 4, _
            bounds.Height - 4)

            Me.nudNumericUpDown.Value = value
            Me.nudNumericUpDown.Visible = True
            AddHandler Me.nudNumericUpDown.ValueChanged, AddressOf NumericUpDownValueChanged
        Else
            Me.nudNumericUpDown.Value = value
            Me.nudNumericUpDown.Visible = False
        End If

        If Me.nudNumericUpDown.Visible Then
            DataGridTableStyle.DataGrid.Invalidate(bounds)
        End If

        Me.nudNumericUpDown.Focus()

    End Sub

    Protected Overrides Function GetPreferredSize(ByVal g As Graphics, _
                                                  ByVal value As Object) As Size
        Return New Size(100, Me.nudNumericUpDown.PreferredHeight + 4)
    End Function

    Protected Overrides Function GetMinimumHeight() As Integer
        Return Me.nudNumericUpDown.PreferredHeight + 4
    End Function

    Protected Overrides Function GetPreferredHeight(ByVal g As Graphics, _
                                                    ByVal value As Object) As Integer
        Return Me.nudNumericUpDown.PreferredHeight + 4
    End Function

    Protected Overloads Overrides Sub Paint(ByVal g As Graphics, _
                                            ByVal bounds As Rectangle, _
                                            ByVal [source] As CurrencyManager, _
                                            ByVal rowNum As Integer)
        Paint(g, bounds, [source], rowNum, False)
    End Sub

    Protected Overloads Overrides Sub Paint(ByVal g As Graphics, _
                                            ByVal bounds As Rectangle, _
                                            ByVal [source] As CurrencyManager, _
                                            ByVal rowNum As Integer, _
                                            ByVal alignToRight As Boolean)
        Paint(g, bounds, [source], rowNum, Brushes.Red, Brushes.Blue, alignToRight)
    End Sub

    Protected Overloads Overrides Sub Paint(ByVal g As Graphics, _
                                            ByVal bounds As Rectangle, _
                                            ByVal [source] As CurrencyManager, _
                                            ByVal rowNum As Integer, _
                                            ByVal backBrush As Brush, _
                                            ByVal foreBrush As Brush, _
                                            ByVal alignToRight As Boolean)

        Dim o As Object = Me.GetColumnValueAtRow([source], rowNum)
        Dim value As Decimal

        If IsDBNull(o) Then
            value = Decimal.Parse(Me.NullText)
        Else
            value = CDec(o)
        End If

        g.FillRectangle(backBrush, bounds)
        bounds.Offset(0, 2)
        bounds.Height -= 2
        g.DrawString(value.ToString(Formatter), Me.DataGridTableStyle.DataGrid.Font, foreBrush, RectangleF.FromLTRB(bounds.X, bounds.Y, bounds.Right, bounds.Bottom))

    End Sub

    Protected Overrides Sub SetDataGridInColumn(ByVal value As DataGrid)
        MyBase.SetDataGridInColumn(value)
        If Not (Me.nudNumericUpDown.Parent Is Nothing) Then
            Me.nudNumericUpDown.Parent.Controls.Remove(Me.nudNumericUpDown)
        End If
        If Not (value Is Nothing) Then
            value.Controls.Add(Me.nudNumericUpDown)
        End If
    End Sub

    Private Sub NumericUpDownValueChanged(ByVal sender As Object, _
                                          ByVal e As EventArgs)
        If Not Me.isEditing Then
            Dim value As Decimal = Me.nudNumericUpDown.Value
            Me.isEditing = True
            RemoveHandler Me.nudNumericUpDown.ValueChanged, AddressOf NumericUpDownValueChanged
            MyBase.ColumnStartedEditing(Me.nudNumericUpDown)
            AddHandler Me.nudNumericUpDown.ValueChanged, AddressOf NumericUpDownValueChanged
            Me.nudNumericUpDown.Value = value
        End If
    End Sub

    Protected Overrides Sub EnterNullValue()
        Me.nudNumericUpDown.Value = Decimal.Parse(Me.NullText)
    End Sub

    Private Sub HideControl(ByVal sender As Object, _
                            ByVal e As EventArgs)

        Me.nudNumericUpDown.Bounds = Rectangle.Empty

    End Sub

End Class
' This example shows how to create your own column style that
' hosts a control, in this case, a DateTimePicker.
'Public Class DataNumericUpDownColumn
'    Inherits DataGridColumnStyle

'    Private CustomNumericUpDown1 As New CustomNumericUpDown

'    ' The isEditing field tracks whether or not the user is
'    ' editing data with the hosted control.
'    Private isEditing As Boolean

'    Public Sub New()
'        CustomNumericUpDown1.Visible = False
'    End Sub

'    Protected Overrides Sub Abort(ByVal rowNum As Integer)
'        isEditing = False
'        RemoveHandler CustomNumericUpDown1.ValueChanged, _
'            AddressOf NumericUpDownValueChanged
'        Invalidate()
'    End Sub

'    Protected Overrides Function Commit _
'        (ByVal dataSource As CurrencyManager, ByVal rowNum As Integer) _
'        As Boolean

'        CustomNumericUpDown1.Bounds = Rectangle.Empty

'        RemoveHandler CustomNumericUpDown1.ValueChanged, _
'            AddressOf NumericUpDownValueChanged

'        If Not isEditing Then
'            Return True
'        End If
'        isEditing = False

'        Try
'            Dim value As DateTime = CustomNumericUpDown1.Value
'            SetColumnValueAtRow(dataSource, rowNum, value)
'        Catch
'        End Try

'        Invalidate()
'        Return True
'    End Function

'    Protected Overloads Overrides Sub Edit( _
'        ByVal [source] As CurrencyManager, _
'        ByVal rowNum As Integer, _
'        ByVal bounds As Rectangle, _
'        ByVal [readOnly] As Boolean, _
'        ByVal displayText As String, _
'        ByVal cellIsVisible As Boolean)

'        Dim value As Integer = _
'        CType(GetColumnValueAtRow([source], rowNum), Integer)
'        If cellIsVisible Then
'            CustomNumericUpDown1.Bounds = New Rectangle _
'            (bounds.X + 2, bounds.Y + 2, bounds.Width - 4, _
'            bounds.Height - 4)

'            CustomNumericUpDown1.Value = value
'            CustomNumericUpDown1.Visible = True
'            AddHandler CustomNumericUpDown1.ValueChanged, _
'            AddressOf NumericUpDownValueChanged
'        Else
'            CustomNumericUpDown1.Value = value
'            CustomNumericUpDown1.Visible = False
'        End If

'        If CustomNumericUpDown1.Visible Then
'            DataGridTableStyle.DataGrid.Invalidate(bounds)
'        End If

'        CustomNumericUpDown1.Focus()

'    End Sub

'    Protected Overrides Function GetPreferredSize( _
'        ByVal g As Graphics, _
'        ByVal value As Object) As Size

'        Return New Size(100, CustomNumericUpDown1.PreferredHeight + 4)

'    End Function

'    Protected Overrides Function GetMinimumHeight() As Integer
'        Return CustomNumericUpDown1.PreferredHeight + 4
'    End Function

'    Protected Overrides Function GetPreferredHeight( _
'        ByVal g As Graphics, ByVal value As Object) As Integer

'        Return CustomNumericUpDown1.PreferredHeight + 4

'    End Function

'    Protected Overloads Overrides Sub Paint( _
'        ByVal g As Graphics, ByVal bounds As Rectangle, _
'        ByVal [source] As CurrencyManager, ByVal rowNum As Integer)

'        Paint(g, bounds, [source], rowNum, False)

'    End Sub

'    Protected Overloads Overrides Sub Paint(ByVal g As Graphics, _
'        ByVal bounds As Rectangle, ByVal [source] As CurrencyManager, _
'        ByVal rowNum As Integer, ByVal alignToRight As Boolean)

'        Paint(g, bounds, [source], rowNum, Brushes.Red, _
'            Brushes.Blue, alignToRight)

'    End Sub

'    Protected Overloads Overrides Sub Paint(ByVal g As Graphics, _
'        ByVal bounds As Rectangle, ByVal [source] As CurrencyManager, _
'        ByVal rowNum As Integer, ByVal backBrush As Brush, _
'        ByVal foreBrush As Brush, ByVal alignToRight As Boolean)

'        Dim [value] As Integer = _
'        CType(GetColumnValueAtRow([source], rowNum), Integer)
'        Dim rect As Rectangle = bounds
'        g.FillRectangle(backBrush, rect)
'        rect.Offset(0, 2)
'        rect.Height -= 2
'        'g.DrawString([date].ToString("d"), _
'        '    Me.DataGridTableStyle.DataGrid.Font, foreBrush, _
'        '    RectangleF.FromLTRB(rect.X, rect.Y, rect.Right, rect.Bottom))

'    End Sub

'    Protected Overrides Sub SetDataGridInColumn(ByVal value As DataGrid)
'        MyBase.SetDataGridInColumn(value)
'        If Not (CustomNumericUpDown1.Parent Is Nothing) Then
'            CustomNumericUpDown1.Parent.Controls.Remove(CustomNumericUpDown1)
'        End If
'        If Not (value Is Nothing) Then
'            value.Controls.Add(CustomNumericUpDown1)
'        End If
'    End Sub

'    Private Sub TimePickerValueChanged( _
'        ByVal sender As Object, ByVal e As EventArgs)

'        ' Remove the handler to prevent it from being called twice in a row.
'        RemoveHandler CustomNumericUpDown1.ValueChanged, _
'            AddressOf NumericUpDownValueChanged
'        Me.isEditing = True
'        MyBase.ColumnStartedEditing(CustomNumericUpDown1)

'    End Sub
'    Private Sub gotfocus( _
'        ByVal sender As Object, ByVal e As EventArgs)
'    End Sub
'    Private Sub lostfocus( _
'        ByVal sender As Object, ByVal e As EventArgs)

'    End Sub
'End Class

'Public Class CustomNumericUpDown
'    Inherits NumericUpDown

'    Protected Overrides Function ProcessKeyMessage(ByRef m As Message) As Boolean
'        ' Keep all the keys for the DateTimePicker.
'        Return ProcessKeyEventArgs(m)
'    End Function

'End Class