Imports System.ComponentModel
Imports System.Text.RegularExpressions
Public Class gFormBase
    Inherits System.Windows.Forms.Form

#Region " Windows Form Designer generated code "

    Public Sub New()
        MyBase.New()

        'This call is required by the Windows Form Designer.
        InitializeComponent()

        'Add any initialization after the InitializeComponent() call

    End Sub

    ''Form overrides dispose to clean up the component list.
    'Protected Overloads Overrides Sub Dispose(ByVal disposing As Boolean)
    '    If disposing Then
    '        If Not (components Is Nothing) Then
    '            components.Dispose()
    '        End If
    '    End If
    '    'Try
    '    MyBase.Dispose(disposing)
    '    'Catch ex As Exception
    '    'End Try
    'End Sub


    Protected WithEvents ToolTip1 As System.Windows.Forms.ToolTip
    Protected WithEvents HelpProvider1 As System.Windows.Forms.HelpProvider
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()
        Me.components = New System.ComponentModel.Container
        Dim resources As System.ComponentModel.ComponentResourceManager = New System.ComponentModel.ComponentResourceManager(GetType(gFormBase))
        Me.ToolTip1 = New System.Windows.Forms.ToolTip(Me.components)
        Me.HelpProvider1 = New System.Windows.Forms.HelpProvider
        Me.SuspendLayout()
        '
        'gFormBase
        '
        Me.AutoScaleBaseSize = New System.Drawing.Size(5, 13)
        Me.ClientSize = New System.Drawing.Size(792, 566)
        Me.Icon = CType(resources.GetObject("$this.Icon"), System.Drawing.Icon)
        Me.Name = "gFormBase"
        Me.ShowInTaskbar = False
        Me.Text = "gForm"
        Me.ResumeLayout(False)

    End Sub

#End Region

    'Private m_FocusBackColor As Color = SystemColors.Window
    Private m_FocusBackColor As Color = System.Drawing.Color.LightGray
    Public DisabledBackColor As System.Drawing.Color = Windows.Forms.Button.DefaultBackColor
    Public DisabledForeColor As System.Drawing.Color = System.Drawing.Color.DarkGray
    Public ActiveBackColor As System.Drawing.Color = System.Drawing.Color.White
    Public ActiveForeColor As System.Drawing.Color = System.Drawing.Color.Black
    <Description("The background color when the control has the focus")> _
    Public Property FocusBackColor() As Color
        Get
            Return m_FocusBackColor
        End Get
        Set(ByVal Value As Color)
            m_FocusBackColor = Value
        End Set
    End Property

    Private m_SelectOnFocus As Boolean

    <Description("If true, the contents of a control is automatically selected when the control gets the input focus")> _
    Public Property SelectOnFocus() As Boolean
        Get
            Return m_SelectOnFocus
        End Get
        Set(ByVal Value As Boolean)
            m_SelectOnFocus = Value
        End Set
    End Property

    Public Shared ReadOnly Forms As New ArrayList

    Protected Overrides Sub OnLoad(ByVal e As System.EventArgs)
        MyBase.OnLoad(e)
        Forms.Add(Me)
        If Me.DesignMode Then Exit Sub

        For Each ctrl As Control In GetChildControls(Me)
            If ctrl.BackColor.Equals(SystemColors.Window) Or ctrl.BackColor.Equals(DisabledBackColor) Then
                AddHandler ctrl.Enter, AddressOf Control_Enter
                AddHandler ctrl.Leave, AddressOf Control_Leave
            End If

            Dim tooltip As String = ToolTip1.GetToolTip(ctrl)
            If Not tooltip Is Nothing Then
                ToolTip1.SetToolTip(ctrl, Regex.Unescape(tooltip))
            End If
            Dim helpString As String = HelpProvider1.GetHelpString(ctrl)
            If Not helpString Is Nothing Then
                HelpProvider1.SetHelpString(ctrl, Regex.Unescape(helpString))
            End If
        Next
        Me.Visible = False
    End Sub

    Protected Overrides Sub OnClosed(ByVal e As System.EventArgs)
        Forms.Remove(Me)
        MyBase.OnClosed(e)
    End Sub

    Dim saveBackColor As Color

    Private Sub Control_Enter(ByVal sender As Object, ByVal e As EventArgs)
        'Dim ctrl As Control = DirectCast(sender, Control)
        'saveBackColor = ctrl.BackColor
        'If TypeOf ctrl Is Button _
        'Or TypeOf ctrl Is TabControl _
        'Or TypeOf ctrl Is TabPage _
        'Or TypeOf ctrl Is DataGrid _
        'Or TypeOf ctrl Is GroupBox _
        'Or ctrl.BackColor.Equals(DisabledBackColor) Then
        'Else
        '    ctrl.BackColor = Me.FocusBackColor
        'End If
        'If SelectOnFocus AndAlso TypeOf ctrl Is TextBoxBase Then
        '    DirectCast(ctrl, TextBoxBase).SelectAll()
        'End If
    End Sub

    Private Sub Control_Leave(ByVal sender As Object, ByVal e As EventArgs)
        'Dim ctrl As Control = DirectCast(sender, Control)
        'Try
        '    ctrl.BackColor = saveBackColor
        'Catch ex As Exception
        '    If Not ctrl.Name.Contains("DataGrid") Then
        '        MsgBox("Error Encountered: " + ex.Message)
        '    End If
        'End Try
    End Sub

    Protected Function GetChildControls(ByVal ctrl As Control) As Control()
        Dim al As New ArrayList
        al.Add(ctrl)
        For Each c As Control In ctrl.Controls
            al.AddRange(GetChildControls(c))
        Next
        Return DirectCast(al.ToArray(GetType(Control)), Control())
    End Function
End Class
