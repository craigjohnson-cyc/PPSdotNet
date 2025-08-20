Public Class ImpExp

    Friend WithEvents cusBehaviorImpExp As cusBehaviorImpExp

    Private Sub ImpExp_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load

        cusBehaviorImpExp.ActionOnImpExp_Load(sender, e)

    End Sub

    Private Sub Button2_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button2.Click

        cusBehaviorImpExp.ActionOnButton2_Click(sender, e)

    End Sub

    Private Sub Button3_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button3.Click

        cusBehaviorImpExp.ActionOnButton3_Click(sender, e)

    End Sub

    Private Sub Button1_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button1.Click

        cusBehaviorImpExp.ActionOnButton1_Click(sender, e)

    End Sub

    Private Sub RadioButton1_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles RadioButton1.CheckedChanged

        cusBehaviorImpExp.ActionOnRadioButton1_CheckedChanged(sender, e)

    End Sub

    Private Sub RadioButton2_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles RadioButton2.CheckedChanged

        cusBehaviorImpExp.ActionOnRadioButton2_CheckedChanged(sender, e)

    End Sub

End Class