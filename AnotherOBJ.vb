Public Class AnotherOBJ

    Friend WithEvents cusBehaviorAnotherObj As cusBehaviorAnotherObj

    Private Sub AnotherOBJ_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load

        cusBehaviorAnotherObj.ActionOnAnotherOBJ_Load(sender, e)

    End Sub

    Private Sub ComboBox1_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles ComboBox1.SelectedIndexChanged

        cusBehaviorAnotherObj.ActionOnComboBox1_SelectedIndexChanged(sender, e)

    End Sub

    Private Sub Button1_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button1.Click

        cusBehaviorAnotherObj.ActionOnButton1_Click(sender, e)
        Me.Close()

    End Sub

    Private Sub Button2_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button2.Click

        cusBehaviorAnotherObj.ActionOnButton2_Click(sender, e)
        Me.Close()

    End Sub
End Class