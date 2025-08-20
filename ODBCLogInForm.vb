Public Class ODBCLogInForm

    Friend WithEvents cusBehaviorODBCLogIn As New PPSmain.cusBehaviorODBCLogIn

    Public Property odbcServerName() As String
        Get
            Return Me.TextBox1.Text
        End Get
        Set(ByVal value As String)
            Me.TextBox1.Text = value
            Me.TextBox1.Refresh()
        End Set
    End Property

    Public Property odbcDataBase() As String
        Get
            Return Me.TextBox2.Text
        End Get
        Set(ByVal value As String)

        End Set
    End Property

    Public Property odbcUserName() As String
        Get
            Return Me.TextBox3.Text
        End Get
        Set(ByVal value As String)

        End Set
    End Property

    Public Property odbcUserPW() As String
        Get
            Return Me.TextBox4.Text
        End Get
        Set(ByVal value As String)

        End Set
    End Property

    'Private Shadows Sub MouseDown(ByVal sender As System.Object, ByVal ne As System.Windows.Forms.NavigateEventArgs)
    '    cusBehaviorODBCLogIn.MouseIsDown = 1
    '    MouseDown(sender, ne)
    'End Sub

    'Private Shadows Sub MouseUp(ByVal sender As System.Object, ByVal ne As System.Windows.Forms.NavigateEventArgs)
    '    cusBehaviorODBCLogIn.MouseIsDown = 0
    '    MouseDown(sender, ne)
    'End Sub

    'Private Sub TextBox1_KeyPress(ByVal sender As Object, ByVal e As System.Windows.Forms.KeyPressEventArgs) Handles TextBox1.KeyPress

    '    cusBehaviorODBCLogIn.ActionOnTextBox1_KeyPress(sender, e)

    'End Sub

    'Private Sub TextBox2_KeyPress(ByVal sender As Object, ByVal e As System.Windows.Forms.KeyPressEventArgs) Handles TextBox2.KeyPress

    '    cusBehaviorODBCLogIn.ActionOnTextBox2_KeyPress(sender, e)

    'End Sub

    'Private Sub TextBox3_KeyPress(ByVal sender As Object, ByVal e As System.Windows.Forms.KeyPressEventArgs) Handles TextBox3.KeyPress

    '    cusBehaviorODBCLogIn.ActionOnTextBox3_KeyPress(sender, e)

    'End Sub

    'Private Sub TextBox4_KeyPress(ByVal sender As Object, ByVal e As System.Windows.Forms.KeyPressEventArgs) Handles TextBox4.KeyPress

    '    cusBehaviorODBCLogIn.ActionOnTextBox4_KeyPress(sender, e)

    'End Sub

    Private Sub Button1_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button1.Click

        cusBehaviorODBCLogIn.ActionOnButton1_Click(sender, e, Me)

    End Sub

    'Private Sub Button2_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button2.Click
    '    Application.Exit()
    'End Sub

    'Private Sub ODBCLogInForm_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load

    '    cusBehaviorODBCLogIn.ActionOnODBCLogInForm_Load(sender, e)

    'End Sub

    'Private Sub ODBCLogInForm_Activated(ByVal sender As Object, ByVal e As System.EventArgs) Handles MyBase.Activated

    '    cusBehaviorODBCLogIn.ActionOnODBCLogInForm_Activated(sender, e)

    'End Sub


End Class
