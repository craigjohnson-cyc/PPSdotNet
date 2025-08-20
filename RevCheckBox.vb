Imports System.Drawing
Imports System.Windows.forms
Public Class RevCheckBox
    Inherits System.Windows.Forms.CheckBox
    'Inherits DataGridBoolColumn

#Region " Component Designer generated code "

    Public Sub New()
        MyBase.New()

        ' This call is required by the Component Designer.
        InitializeComponent()

        'Add any initialization after the InitializeComponent() call

    End Sub

    'Control overrides dispose to clean up the component list.
    Protected Overloads Overrides Sub Dispose(ByVal disposing As Boolean)
        If disposing Then
            If Not (components Is Nothing) Then
                components.Dispose()
            End If
        End If
        MyBase.Dispose(disposing)
    End Sub

    'Required by the Control Designer
    Private components As System.ComponentModel.IContainer

    ' NOTE: The following procedure is required by the Component Designer
    ' It can be modified using the Component Designer.  Do not modify it
    ' using the code editor.
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()
        components = New System.ComponentModel.Container
    End Sub

#End Region

    Protected Overrides Sub OnPaint(ByVal pe As System.Windows.Forms.PaintEventArgs)
        MyBase.OnPaint(pe)
        Dim g As System.Drawing.Graphics
        'Dim colNum As Integer = Me.DataGridTableStyle.GridColumnStyles.IndexOf(Me)
        Dim rct As Rectangle = New Rectangle(Bounds.Top, Bounds.Left, Bounds.Height, Bounds.Width)
        g.FillRectangle(New SolidBrush(Color.White), rct)
        'used to handle the boolchanging
        'Dim z As Integer
        'For z = 0 To StaffForm.controls.count - 1
        '    'If CType(CType(StaffForm.controls.item(z), Object), System.Windows.Forms.DataGrid).AccessibleName = "DataGrid" Then
        '    Try
        '        If StaffForm.controls.item(z).AccessibleName.toupper = "DATAGRID" Then
        '            'Select Case StaffForm.controls.item(z).Rows(rowNum).columns(31).value
        '            Select Case StaffForm.controls.item(z).currentcell.columnnumber
        '                Case False
        '                    g.FillRectangle(New SolidBrush(Color.White), rct)
        '                    g.DrawLine(New System.Drawing.Pen(Color.Red, 2), rct.X, rct.Y, rct.X + rct.Height, rct.Y + rct.Width)
        '                    g.DrawLine(New System.Drawing.Pen(Color.Red, 2), rct.X + rct.Height, rct.Y, rct.X, rct.Y + rct.Width)
        '                Case True
        '                    g.FillRectangle(New SolidBrush(Color.White), rct)
        '            End Select
        '        End If

        '    Catch ex As Exception

        '    End Try
        'Next
        Select Case Me.CheckState
            Case CheckState.Checked
                g.FillRectangle(New SolidBrush(Color.White), rct)
                g.DrawLine(New System.Drawing.Pen(Color.Red, 2), rct.X, rct.Y, rct.X + rct.Height, rct.Y + rct.Width)
                g.DrawLine(New System.Drawing.Pen(Color.Red, 2), rct.X + rct.Height, rct.Y, rct.X, rct.Y + rct.Width)
            Case CheckState.Indeterminate
                g.FillRectangle(New SolidBrush(Color.Green), rct)
            Case CheckState.Unchecked
                g.FillRectangle(New SolidBrush(Color.White), rct)
        End Select

        'Add your custom paint code here
    End Sub

End Class
