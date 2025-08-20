Imports System.Drawing
Imports System.Windows.forms

Public Class ClickableBooleanColumn
    Inherits DataGridBoolColumn

    'changed event
    Public Event BoolValueChanged As BoolValueChangedEventHandler

    'set variables to start tracking bool changes
    Protected Overloads Overrides Sub Edit(ByVal [source] As System.Windows.Forms.CurrencyManager, ByVal rowNum As Integer, ByVal bounds As System.Drawing.Rectangle, ByVal [readOnly] As Boolean, ByVal instantText As String, ByVal cellIsVisible As Boolean)
        lockValue = True
        beingEdited = True
        saveRow = rowNum
        saveValue = CBool(MyBase.GetColumnValueAtRow([source], rowNum))
        MyBase.Edit([source], rowNum, bounds, [readOnly], instantText, cellIsVisible)
    End Sub 'Edit

    'overridden to handle BoolChange event
    Protected Overloads Overrides Sub Paint(ByVal g As System.Drawing.Graphics, ByVal bounds As System.Drawing.Rectangle, ByVal [source] As System.Windows.Forms.CurrencyManager, ByVal rowNum As Integer, ByVal backBrush As System.Drawing.Brush, ByVal foreBrush As System.Drawing.Brush, ByVal alignToRight As Boolean)
        Dim colNum As Integer = Me.DataGridTableStyle.GridColumnStyles.IndexOf(Me)
        'Dim rct As Rectangle = New Rectangle(bounds.Top, bounds.Left, bounds.Height, bounds.Width)
        g.FillRectangle(New SolidBrush(Color.White), bounds)
        'used to handle the boolchanging
        ManageBoolValueChanging(rowNum, colNum)
        Dim z As Integer
        '        For z = 0 To StaffForm.controls.count - 1
        'If CType(CType(StaffForm.controls.item(z), Object), System.Windows.Forms.DataGrid).AccessibleName = "DataGrid" Then
        '        Try
        'If StaffForm.controls.item(z).AccessibleName.toupper = "DATAGRID" Then
        'Select Case StaffForm.controls.item(z).Rows(rowNum).columns(31).value
        'Select Case StaffForm.controls.item(z).currentcell.columnnumber
        '    Case False
        'staffform.dsStaff.Tables("Staff").Rows(staffform.StaffGrid.CurrentRowIndex)(31)
        Try
            Select Case StaffForm.dsStaff.Tables("Staff").Rows(rowNum)(31)
                Case False 'CheckState.Checked
                    g.FillRectangle(New SolidBrush(Color.White), bounds)
                    'g.DrawLine(New System.Drawing.Pen(Color.Red, 2), bounds.X, bounds.Y, bounds.X + bounds.Height, bounds.Y + bounds.Width)
                    'g.DrawLine(New System.Drawing.Pen(Color.Red, 2), bounds.X + bounds.Height, bounds.Y, bounds.X, bounds.Y + bounds.Width)
                    g.DrawLine(New System.Drawing.Pen(Color.Red, 2), bounds.X, bounds.Y, bounds.X + bounds.Width, bounds.Y + bounds.Height)
                    g.DrawLine(New System.Drawing.Pen(Color.Red, 2), bounds.X + bounds.Width, bounds.Y, bounds.X, bounds.Y + bounds.Height)
                    'Case CheckState.Indeterminate
                    '    g.FillRectangle(New SolidBrush(Color.Gray), bounds)
                Case True 'CheckState.Unchecked
                    g.FillRectangle(New SolidBrush(Color.White), bounds)
            End Select

        Catch ex As Exception
            Try
                Select Case FindCliForm.dsCli.Tables("Clients").Rows(rowNum)(4)
                    Case False 'CheckState.Checked
                        g.FillRectangle(New SolidBrush(Color.White), bounds)
                        'g.DrawLine(New System.Drawing.Pen(Color.Red, 2), bounds.X, bounds.Y, bounds.X + bounds.Height, bounds.Y + bounds.Width)
                        'g.DrawLine(New System.Drawing.Pen(Color.Red, 2), bounds.X + bounds.Height, bounds.Y, bounds.X, bounds.Y + bounds.Width)
                        g.DrawLine(New System.Drawing.Pen(Color.Red, 2), bounds.X, bounds.Y, bounds.X + bounds.Width, bounds.Y + bounds.Height)
                        g.DrawLine(New System.Drawing.Pen(Color.Red, 2), bounds.X + bounds.Width, bounds.Y, bounds.X, bounds.Y + bounds.Height)
                        'Case CheckState.Indeterminate
                        '    g.FillRectangle(New SolidBrush(Color.Gray), bounds)
                    Case True 'CheckState.Unchecked
                        g.FillRectangle(New SolidBrush(Color.White), bounds)
                End Select

            Catch ex2 As Exception
                'Select Case PPSmain.Census.ds_Stays.Tables(0).Rows(rowNum)(5)
                '    Case False
                '    Case True
                '        g.FillRectangle(New SolidBrush(Color.White), bounds)
                'End Select
                'Dim colNum As Integer = Me.DataGridTableStyle.GridColumnStyles.IndexOf(Me)

                'used to handle the boolchanging
                ManageBoolValueChanging(rowNum, colNum)
            End Try

        End Try
        'End If

        'Catch ex As Exception
        'End Try
        'Next

        'MyBase.Paint(g, bounds, [source], rowNum, backBrush, New SolidBrush(Color.Red), alignToRight)

    End Sub 'Paint 

    'turn off tracking bool changes
    Protected Overrides Function Commit(ByVal dataSource As System.Windows.Forms.CurrencyManager, ByVal rowNum As Integer) As Boolean
        lockValue = True
        beingEdited = False
        Return MyBase.Commit(dataSource, rowNum)
    End Function 'Commit

    Private saveValue As Boolean = False
    Private saveRow As Integer = -1
    Private lockValue As Boolean = False
    Private beingEdited As Boolean = False
    Public Const VK_SPACE As Integer = 32

    'needed to get the space bar changing of the bool value
    <System.Runtime.InteropServices.DllImport("user32.dll")> _
    Shared Function GetKeyState(ByVal nVirtKey As Integer) As Short
    End Function

    'fire the bool change event if the value changes
    Private Sub ManageBoolValueChanging(ByVal rowNum As Integer, ByVal colNum As Integer)

        Dim dg As DataGrid = Me.DataGridTableStyle.DataGrid
        Dim mousePos As Point = dg.PointToClient(Control.MousePosition)
        Dim isClickInCell As Boolean = Control.MouseButtons = MouseButtons.Left AndAlso dg.GetCellBounds(dg.CurrentCell).Contains(mousePos)

        Dim changing As Boolean = dg.Focused AndAlso isClickInCell OrElse GetKeyState(VK_SPACE) < 0
        ' or spacebar
        If Not lockValue AndAlso beingEdited AndAlso changing AndAlso saveRow = rowNum Then
            saveValue = Not saveValue
            lockValue = False

            'fire the event
            Dim e As New BoolValueChangedEventArgs(rowNum, colNum, saveValue)
            RaiseEvent BoolValueChanged(Me, e)
        End If
        If saveRow = rowNum Then
            lockValue = False
        End If
    End Sub 'ManageBoolValueChanging
End Class
