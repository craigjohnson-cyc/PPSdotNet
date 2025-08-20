Public Class SQLCommand

    Friend WithEvents cusBehaviorSQLCommand As cusBehaviorSQLCommand

    Private Sub SQLCommand_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load

        cusBehaviorSQLCommand.ActionOnSQLCommand_Load(sender, e)

    End Sub
    'Private Sub FormOK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormOK.Click
    Public Overrides Sub OnOkClick(ByVal e As System.EventArgs)

        cusBehaviorSQLCommand.ActionOnOkClick(e)

    End Sub
    'Private Sub FormCancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormCancel.Click
    Public Overrides Sub OnCancelClick(ByVal e As System.EventArgs)

        cusBehaviorSQLCommand.ActionOnCancelClick(e)
        MyBase.OnCancelClick(e)

    End Sub

    Private Sub Edit1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Edit1.GotFocus

        cusBehaviorSQLCommand.ActionOnEdit1_GotFocus(sender, e)

    End Sub

    Private Sub Command3_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Command3.Click

        cusBehaviorSQLCommand.ActionOnCommand3_Click(sender, e)

    End Sub
    Private Sub Command2_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Command2.Click

        cusBehaviorSQLCommand.ActionOnCommand2_Click(sender, e)

    End Sub
End Class

