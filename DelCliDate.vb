Public Class DelCliDate

    Friend WithEvents cusBehaviorDelCliDate As cusBehaviorDelCliDate

    Private Sub DelCliDate_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load

        cusBehaviorDelCliDate.DelCliDate_Load(sender, e)

    End Sub

    Private Sub Button1_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button1.Click

        cusBehaviorDelCliDate.ActionOnButton1_Click(sender, e)

    End Sub

    Private Sub Button2_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button2.Click

        cusBehaviorDelCliDate.ActionOnButton2_Click(sender, e)

    End Sub
End Class