Public Class EventView

    Friend WithEvents cusBehaviorEventView As cusBehaviorEventView

    Private Sub EventView_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load

        cusBehaviorEventView.ActionOnEventView_Load(sender, e)

    End Sub

    Private Sub FormOK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormOK.Click

        cusBehaviorEventView.ActionOnFormOK_Click(sender, e)

    End Sub

    Private Sub FormCancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormCancel.Click

        cusBehaviorEventView.ActionOnFormCancel_Click(sender, e)

    End Sub

    Private Sub CheckBox1_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles CheckBox1.CheckedChanged

        cusBehaviorEventView.ActionOnCheckBox1_CheckedChanged(sender, e)

    End Sub

    Private Sub CheckBox2_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles CheckBox2.CheckedChanged

        cusBehaviorEventView.ActionOnCheckBox2_CheckedChanged(sender, e)

    End Sub

    Private Sub CheckBox3_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles CheckBox3.CheckedChanged

        cusBehaviorEventView.ActionOnCheckBox3_CheckedChanged(sender, e)

    End Sub

    Private Sub CheckBox4_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles CheckBox4.CheckedChanged

        cusBehaviorEventView.ActionOnCheckBox4_CheckedChanged(sender, e)

    End Sub

    Private Sub CheckBox5_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles CheckBox5.CheckedChanged

        cusBehaviorEventView.ActionOnCheckBox5_CheckedChanged(sender, e)

    End Sub

End Class
