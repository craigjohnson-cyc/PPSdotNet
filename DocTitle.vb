Public Class DocTitle

    Friend WithEvents cusbehaviorDocTitle As cusbehaviorDocTitle

    Private Sub DocTitle_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load

        cusbehaviorDocTitle.ActionOnDocTitle_Load(sender, e)

    End Sub

    Private Sub Button1_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button1.Click

        cusbehaviorDocTitle.ActionOnButton1_Click(sender, e)

    End Sub
End Class