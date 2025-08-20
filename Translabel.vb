
Imports System.Drawing.Drawing2D
Imports System.ComponentModel
Imports System.Drawing.Text

Public Class Translabel

    Inherits System.Windows.Forms.UserControl

#Region " Windows Form Designer generated code "

    Public Sub New()
        MyBase.New()

        'This call is required by the Windows Form Designer.
        InitializeComponent()

        'Add any initialization after the InitializeComponent() call
        '- Optmize for drawing/graphics>
        Me.SetStyle(ControlStyles.DoubleBuffer, True)
        Me.SetStyle(ControlStyles.UserPaint, True)
        Me.SetStyle(ControlStyles.AllPaintingInWmPaint, True)
        Me.SetStyle(ControlStyles.ResizeRedraw, True)
        Me.UpdateStyles()
        'Setup props
        _Path = New GraphicsPath
        _Path.AddRectangle(GetClientRect)
        '- setup more props>
        'Text = ""
        'ForeColor = Color.Blue

    End Sub

    'UserControl1 overrides dispose to clean up the component list.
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
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()
        '
        'Translabel
        '
        Me.Font = New System.Drawing.Font("Arial", 9.0!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.Name = "Translabel"
        Me.Size = New System.Drawing.Size(128, 40)

    End Sub

#End Region

    Protected _Path As GraphicsPath = Nothing

    Protected Overrides Sub OnTextChanged(ByVal e As System.EventArgs)

        If Not _Path Is Nothing Then _Path.Dispose()
        _Path = New GraphicsPath
        'TextRenderingHint = AntiAlias
        If MyBase.Text = String.Empty Then
            '_Path.AddRectangle(GetClientRect) 
            MyBase.Region = Nothing
        Else
            _Path.AddString(MyBase.Text, MyBase.Font.FontFamily, CType(MyBase.Font.Style, Integer), MyBase.Font.Size, Me.GetClientRect, New StringFormat)
            _Path.CloseAllFigures()
        End If
        'only do this at runtime (not in the form designer)
        '< - Taken out so it shows in both modes>
        'If Not DesignMode Then MyBase.Region = New Region(_Path) 
        MyBase.Region = New Region(_Path)
        '< - Refresh - self explainitory>
        MyBase.Refresh()
    End Sub

    Protected Function GetClientRect() As Rectangle
        Return New Rectangle(New Point(0, 0), MyBase.Size)
    End Function

    '< - Place our text property in the appropriate category for UI dev time usage and supply a default value/description>
    <Browsable(True), Category("Appearance"), DefaultValue(""), _
    Description("Transparent Label")> _
    Public Overrides Property Text() As String
        Get
            Return MyBase.Text
        End Get
        Set(ByVal Value As String)
            MyBase.Text = Value
            '< - Refresh so the UC reacts when the prop changes>
            MyBase.Refresh()
        End Set
    End Property

    '< - Place the forecolor prop also in the correct cat. w/default val/desc.>
    <Browsable(True), Category("Appearance"), DefaultValue(GetType(Color), "Desktop"), _
    Description("Transparent Label - The foreground color used to display text and graphics in the control.")> _
    Public Overrides Property ForeColor() As Color
        Get
            Return MyBase.ForeColor
        End Get
        Set(ByVal Value As Color)
            MyBase.ForeColor = Value
            '< - Refresh so the UC reacts when the prop changes>
            MyBase.Refresh()
        End Set
    End Property

    '< - Disabled since there is no background>
    <Browsable(True), Category("Appearance"), DefaultValue(GetType(Color), "Transparent"), Description("Transparent Label Read-Only - Transparent BackColor.")> _
    Public Shadows ReadOnly Property BackColor() As System.Drawing.Color
        Get
            Return Color.Transparent
        End Get
    End Property

    '< - Disabled since there is no background>
    <Browsable(True), Category("Appearance"), DefaultValue(GetType(Image), Nothing), Description("Transparent Label Read-Only - BackgroundImage for Label.")> _
    Public Shadows ReadOnly Property BackgroundImage() As System.Drawing.Image
        Get
            Return Nothing
        End Get
    End Property

    Protected Overrides Sub OnPaint(ByVal e As System.Windows.Forms.PaintEventArgs)
        '< - Taken out so it shows in both modes>
        'If DesignMode Then
        '< - Add smoothing so the text looks better>
        e.Graphics.SmoothingMode = SmoothingMode.AntiAlias
        'e.Graphics.DrawString(MyBase.Text, MyBase.Font, New SolidBrush(MyBase.ForeColor), 0, 0)
        'Else
        e.Graphics.FillPath(New SolidBrush(MyBase.ForeColor), _Path)
        'End If
        MyBase.OnPaint(e)
    End Sub

    Protected Overrides Sub OnLoad(ByVal e As System.EventArgs)
        '< - Added so the control becomes transparent initially at run time.>
        OnTextChanged(e)
    End Sub

End Class
