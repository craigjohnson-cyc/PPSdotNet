Public Class Census

    Friend WithEvents cusBehaviorCensus As cusBehaviorCensus


    Private Sub Census_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load

        cusBehaviorCensus.ActionOnCensus_Load(sender, e)

    End Sub

    Private Sub g1_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1_Insert.Click

        cusBehaviorCensus.ActionOn_g1_Insert_Click(sender, e)

    End Sub

    Private Sub g1_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1_Edit.Click

        cusBehaviorCensus.ActionOn_g1_Edit_Click(sender, e)

    End Sub

    Private Sub g1_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1_Delete.Click

        cusBehaviorCensus.ActionOn_g1_Delete_Click(sender, e)

    End Sub

    Private Sub g1_OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1_OK.Click

        cusBehaviorCensus.ActionOn_g1_OK_Click(sender, e)

    End Sub

    Private Sub g1_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1_Cancel.Click

        cusBehaviorCensus.ActionOn_g1_Cancel_Click(sender, e)

    End Sub

    Private Sub ComboBox1_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles ComboBox1.SelectedIndexChanged

        cusBehaviorCensus.ActionOnComboBox1_SelectedIndexChanged(sender, e)

    End Sub

    Private Sub g3_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g3_Insert.Click

        cusBehaviorCensus.ActionOn_g3_Insert_Click(sender, e)

    End Sub

    Private Sub g3_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g3_Edit.Click

        cusBehaviorCensus.ActionOn_g3_Edit_Click(sender, e)

    End Sub

    Private Sub g3_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g3_Delete.Click

        cusBehaviorCensus.ActionOn_g3_Delete_Click(sender, e)

    End Sub

    Private Sub g3_OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g3_OK.Click

        cusBehaviorCensus.ActionOn_g3_OK_Click(sender, e)

    End Sub

    Private Sub g3_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g3_Cancel.Click

        cusBehaviorCensus.ActionOn_g3_Cancel_Click(sender, e)

    End Sub

    Private Sub Button8_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button8.Click

        cusBehaviorCensus.ActionOnButton8_Click(sender, e)

    End Sub

    Private Sub Button9_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button9.Click

        cusBehaviorCensus.ActionOnButton9_Click(sender, e)

    End Sub

    Private Sub ComboBox2_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles ComboBox2.SelectedIndexChanged

        cusBehaviorCensus.ActionOnComboBox2_SelectedIndexChanged(sender, e)

    End Sub
End Class
