Imports System
Imports System.Data
Imports System.Windows.Forms
Imports System.Drawing
Imports System.ComponentModel

' This example shows how to create your own column style that
' hosts a control, in this case, a DateTimePicker.
Public Class DataGridTimePickerColumn
    Inherits DataGridColumnStyle

    Private customTimePicker1 As New CustomTimePicker
    Private m_DateTimePicker As DateTimePicker
    ' The isEditing field tracks whether or not the user is
    ' editing data with the hosted control.
    Private isEditing As Boolean

    Public Sub New()
        m_DateTimePicker = New DateTimePicker
        customTimePicker1.Visible = False
        customTimePicker1.Format = DateTimePickerFormat.Time
        customTimePicker1.ShowUpDown = True
    End Sub

    Protected Overrides Sub Abort(ByVal rowNum As Integer)
        isEditing = False
        RemoveHandler customTimePicker1.ValueChanged, _
            AddressOf TimePickerValueChanged
        Invalidate()
    End Sub

    Protected Overrides Function Commit _
        (ByVal dataSource As CurrencyManager, ByVal rowNum As Integer) _
        As Boolean

        customTimePicker1.Bounds = Rectangle.Empty

        RemoveHandler customTimePicker1.ValueChanged, _
            AddressOf TimePickerValueChanged

        If Not isEditing Then
            Return True
        End If
        isEditing = False

        Try
            Dim value As DateTime = customTimePicker1.Value
            SetColumnValueAtRow(dataSource, rowNum, value)
        Catch
        End Try

        Invalidate()
        Return True
    End Function

    Protected Overloads Overrides Sub Edit( _
        ByVal [source] As CurrencyManager, _
        ByVal rowNum As Integer, _
        ByVal bounds As Rectangle, _
        ByVal [readOnly] As Boolean, _
        ByVal displayText As String, _
        ByVal cellIsVisible As Boolean)

        Dim value As DateTime = _
        CType(GetColumnValueAtRow([source], rowNum), DateTime)
        If cellIsVisible Then
            customTimePicker1.Bounds = New Rectangle _
            (bounds.X + 2, bounds.Y + 2, bounds.Width - 4, _
            bounds.Height - 4)

            customTimePicker1.Value = value
            customTimePicker1.Visible = True
            customTimePicker1.Format = DateTimePickerFormat.Time
            customTimePicker1.ShowUpDown = True
            AddHandler customTimePicker1.ValueChanged, _
            AddressOf TimePickerValueChanged
        Else
            customTimePicker1.Value = value
            customTimePicker1.Visible = False
        End If

        If customTimePicker1.Visible Then
            DataGridTableStyle.DataGrid.Invalidate(bounds)
        End If

        customTimePicker1.Focus()

    End Sub

    Protected Overrides Function GetPreferredSize( _
        ByVal g As Graphics, _
        ByVal value As Object) As Size

        Return New Size(100, customTimePicker1.PreferredHeight + 4)

    End Function

    Protected Overrides Function GetMinimumHeight() As Integer
        Return customTimePicker1.PreferredHeight + 4
    End Function

    Protected Overrides Function GetPreferredHeight( _
        ByVal g As Graphics, ByVal value As Object) As Integer

        Return customTimePicker1.PreferredHeight + 4

    End Function

    Protected Overloads Overrides Sub Paint( _
        ByVal g As Graphics, ByVal bounds As Rectangle, _
        ByVal [source] As CurrencyManager, ByVal rowNum As Integer)

        Paint(g, bounds, [source], rowNum, False)
        customTimePicker1.Format = DateTimePickerFormat.Time
        customTimePicker1.ShowUpDown = True

    End Sub

    Protected Overloads Overrides Sub Paint(ByVal g As Graphics, _
        ByVal bounds As Rectangle, ByVal [source] As CurrencyManager, _
        ByVal rowNum As Integer, ByVal alignToRight As Boolean)

        Paint(g, bounds, [source], rowNum, Brushes.Red, _
            Brushes.Blue, alignToRight)
        customTimePicker1.Format = DateTimePickerFormat.Time
        customTimePicker1.ShowUpDown = True

    End Sub

    Protected Overloads Overrides Sub Paint(ByVal g As Graphics, _
        ByVal bounds As Rectangle, ByVal [source] As CurrencyManager, _
        ByVal rowNum As Integer, ByVal backBrush As Brush, _
        ByVal foreBrush As Brush, ByVal alignToRight As Boolean)

        Dim [date] As DateTime = _
        CType(GetColumnValueAtRow([source], rowNum), DateTime)
        Dim rect As Rectangle = bounds
        g.FillRectangle(backBrush, rect)
        rect.Offset(0, 2)
        rect.Height -= 2
        g.DrawString([date].ToString("d"), _
            Me.DataGridTableStyle.DataGrid.Font, foreBrush, _
            RectangleF.FromLTRB(rect.X, rect.Y, rect.Right, rect.Bottom))
        customTimePicker1.Format = DateTimePickerFormat.Time
        customTimePicker1.ShowUpDown = True

    End Sub

    Protected Overrides Sub SetDataGridInColumn(ByVal value As DataGrid)
        MyBase.SetDataGridInColumn(value)
        If Not (customTimePicker1.Parent Is Nothing) Then
            customTimePicker1.Parent.Controls.Remove(customTimePicker1)
        End If
        If Not (value Is Nothing) Then
            value.Controls.Add(customTimePicker1)
        End If
        customTimePicker1.Format = DateTimePickerFormat.Time
        customTimePicker1.ShowUpDown = True
    End Sub

    Private Sub TimePickerValueChanged( _
        ByVal sender As Object, ByVal e As EventArgs)

        ' Remove the handler to prevent it from being called twice in a row.
        RemoveHandler customTimePicker1.ValueChanged, _
            AddressOf TimePickerValueChanged
        Me.isEditing = True
        MyBase.ColumnStartedEditing(customTimePicker1)
        customTimePicker1.Format = DateTimePickerFormat.Time
        customTimePicker1.ShowUpDown = True

    End Sub
    Private Sub gotfocus( _
        ByVal sender As Object, ByVal e As EventArgs)
        customTimePicker1.Format = DateTimePickerFormat.Time
        customTimePicker1.ShowUpDown = True

    End Sub
    Private Sub lostfocus( _
        ByVal sender As Object, ByVal e As EventArgs)
        customTimePicker1.Format = DateTimePickerFormat.Time
        customTimePicker1.ShowUpDown = True

    End Sub
End Class

Public Class CustomTimePicker
    Inherits DateTimePicker

    Protected Overrides Function ProcessKeyMessage(ByRef m As Message) As Boolean
        ' Keep all the keys for the DateTimePicker.
        Return ProcessKeyEventArgs(m)
    End Function

End Class