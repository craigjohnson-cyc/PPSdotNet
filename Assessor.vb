Public Class Assessor

    Friend WithEvents cusBehaviorAssessor As cusBehaviorAssessor


    Private Sub Assessor_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load

        cusBehaviorAssessor.ActionOnAssessor_Load(sender, e)

    End Sub

    Private Sub TabPage1_Leave(ByVal sender As Object, ByVal e As System.EventArgs) Handles TabPage1.Leave

        cusBehaviorAssessor.ActionOnTabPage1_Leave(sender, e)

    End Sub

    Private Sub HTextBox1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles HTextBox1.GotFocus

        cusBehaviorAssessor.ActionOnHTextBox1_GotFocus(sender, e)

    End Sub

    Private Sub HTextBox3_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles HTextBox3.GotFocus

        cusBehaviorAssessor.ActionOnHTextBox3_GotFocus(sender, e)

    End Sub

    Private Sub HTextBox4_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles HTextBox4.GotFocus

        cusBehaviorAssessor.ActionOnHTextBox4_GotFocus(sender, e)

    End Sub

    Private Sub HTextBox5_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles HTextBox5.GotFocus

        cusBehaviorAssessor.ActionOnHTextBox5_GotFocus(sender, e)

    End Sub

    Private Sub ComboBox1_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles ComboBox1.SelectedIndexChanged

        cusBehaviorAssessor.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub ComboBox2_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles ComboBox2.SelectedIndexChanged

        cusBehaviorAssessor.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub g1_Insert_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1_Insert.GotFocus

        cusBehaviorAssessor.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g1_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1_Edit.GotFocus

        cusBehaviorAssessor.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g1_Delete_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1_Delete.GotFocus

        cusBehaviorAssessor.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g1_Options_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1_Options.GotFocus

        cusBehaviorAssessor.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g1_Custom_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1_Custom.GotFocus

        cusBehaviorAssessor.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g1_OK_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1_OK.GotFocus

        cusBehaviorAssessor.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g1_Cancel_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1_Cancel.GotFocus

        cusBehaviorAssessor.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub g2_Insert_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g2_Insert.GotFocus

        cusBehaviorAssessor.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g2_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g2_Edit.GotFocus

        cusBehaviorAssessor.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g2_Delete_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g2_Delete.GotFocus

        cusBehaviorAssessor.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g2_Options_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g2_Options.GotFocus

        cusBehaviorAssessor.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g2_Custom_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g2_Custom.GotFocus

        cusBehaviorAssessor.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g2_OK_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g2_OK.GotFocus

        cusBehaviorAssessor.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g2_Cancel_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g2_Cancel.GotFocus

        cusBehaviorAssessor.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub g3_Insert_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g3_Insert.GotFocus

        cusBehaviorAssessor.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g3_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g3_Edit.GotFocus

        cusBehaviorAssessor.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g3_Delete_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g3_Delete.GotFocus

        cusBehaviorAssessor.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g3_Options_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g3_Options.GotFocus

        cusBehaviorAssessor.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g3_Custom_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g3_Custom.GotFocus

        cusBehaviorAssessor.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g3_OK_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g3_OK.GotFocus

        cusBehaviorAssessor.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g3_Cancel_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g3_Cancel.GotFocus

        cusBehaviorAssessor.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub DataGrid1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid1.GotFocus

        cusBehaviorAssessor.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub DataGrid2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid2.GotFocus

        cusBehaviorAssessor.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub DataGrid3_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid3.GotFocus

        cusBehaviorAssessor.ActionDisableSpellChkr(sender, e)

    End Sub
End Class
