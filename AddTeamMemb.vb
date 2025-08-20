Public Class AddTeamMemb

    Friend WithEvents cusBehaviorAddTeamMemb As cusBehaviorAddTeamMemb

    Private Sub Button3_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button3.Click
        Me.Close()
    End Sub

    Private Sub Button1_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button1.Click

        cusBehaviorAddTeamMemb.ActionOnButton1_Click(sender, e)

    End Sub

    Private Sub Button2_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button2.Click

        cusBehaviorAddTeamMemb.ActionOnButton2_Click(sender, e)

    End Sub

    Private Sub AddTeamMemb_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load

        cusBehaviorAddTeamMemb.ActionOnLoad()
    End Sub
End Class