Public Class Recomend

    Friend WithEvents cusBehaviorRecomend As cusBehaviorRecomend

    Private Sub recomend_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load

        cusBehaviorRecomend.ActionOnRecomend_Load(sender, e)

    End Sub

    Private Sub DataGrid1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid1.GotFocus

        cusBehaviorRecomend.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub DataGrid1_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid1.CurrentCellChanged

        cusBehaviorRecomend.ActionOnDataGrid1_CurrentCellChanged(sender, e)

    End Sub

    Private Sub g1Insert_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1Insert.GotFocus

        cusBehaviorRecomend.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g1Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1Edit.GotFocus

        cusBehaviorRecomend.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g1Delete_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1Delete.GotFocus

        cusBehaviorRecomend.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g1OK_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1Ok.GotFocus

        cusBehaviorRecomend.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g1Cancel_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1Cancel.GotFocus

        cusBehaviorRecomend.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub HTextBox1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles HTextBox1.GotFocus

        cusBehaviorRecomend.ActionOnHTextBox1_GotFocus(sender, e)

    End Sub

    Private Sub HTextBox2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles HTextBox2.GotFocus

        cusBehaviorRecomend.ActionOnHTextBox2_GotFocus(sender, e)

    End Sub

    Private Sub HTextBox3_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles HTextBox3.GotFocus

        cusBehaviorRecomend.ActionOnHTextBox3_GotFocus(sender, e)

    End Sub

    Private Sub ComboBox1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles ComboBox1.GotFocus

        cusBehaviorRecomend.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub ComboBox2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles ComboBox2.GotFocus

        cusBehaviorRecomend.ActionDisableSpellChkr(sender, e)

    End Sub
End Class
