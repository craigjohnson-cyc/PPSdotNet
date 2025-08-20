Public Class Recommendations

    Friend WithEvents cusBehaviorRecommendations As cusBehaviorRecommendations


    Private Sub Recommendations_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load

        cusBehaviorRecommendations.ActionOnRecommendations_Load(sender, e)

    End Sub

    Private Sub DataGrid1_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid1.CurrentCellChanged

        cusBehaviorRecommendations.ActionOnDataGrid1_CurrentCellChanged(sender, e)

    End Sub

    Private Sub g1Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Insert.Click

        cusBehaviorRecommendations.ActionOn_g1Insert_Click(sender, e)

    End Sub

    Private Sub g1Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Edit.Click

        cusBehaviorRecommendations.ActionOn_g1Edit_Click(sender, e)

    End Sub

    Private Sub g1Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Delete.Click

        cusBehaviorRecommendations.ActionOn_g1Delete_Click(sender, e)

    End Sub

    Private Sub g1Ok_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Ok.Click

        cusBehaviorRecommendations.ActionOn_g1Ok_Click(sender, e)

    End Sub

    Private Sub g1Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Cancel.Click

        cusBehaviorRecommendations.ActionOn_g1Cancel_Click(sender, e)

    End Sub

    Private Sub g1Options_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Options.Click

        cusBehaviorRecommendations.ActionOn_g1Options_Click(sender, e)

    End Sub
    'Private Sub FormApply_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormApply.Click
    Public Overrides Sub OnApplyClick(ByVal e As System.EventArgs)

        cusBehaviorRecommendations.ActionOnApplyClick(e)

    End Sub

    'Private Sub FormOK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormOK.Click
    Public Overrides Sub OnOkClick(ByVal e As System.EventArgs)

        cusBehaviorRecommendations.ActionOnOkClick(e)
        MyBase.OnOkClick(e)

    End Sub

    'Private Sub FormCancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormCancel.Click
    Public Overrides Sub OnCancelClick(ByVal e As System.EventArgs)

        cusBehaviorRecommendations.ActionOnCancelClick(e)
        MyBase.OnCancelClick(e)

    End Sub

    Private Sub Text1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Text1.GotFocus

        cusBehaviorRecommendations.ActionOnText1_GotFocus(sender, e)

    End Sub

    Private Sub Edit1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Edit1.GotFocus

        cusBehaviorRecommendations.ActionOnEdit1_GotFocus(sender, e)

    End Sub

    Private Sub Edit2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Edit2.GotFocus

        cusBehaviorRecommendations.ActionOnEdit2_GotFocus(sender, e)

    End Sub

    Private Sub Combo1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Combo1.GotFocus

        cusBehaviorRecommendations.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub Combo1_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Combo1.SelectedIndexChanged

        cusBehaviorRecommendations.ActionOnCombo1_SelectedIndexChanged(sender, e)

    End Sub

    Private Sub DataGrid1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid1.GotFocus

        cusBehaviorRecommendations.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub g1Insert_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1Insert.GotFocus

        cusBehaviorRecommendations.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g1Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1Edit.GotFocus

        cusBehaviorRecommendations.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g1Delete_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1Delete.GotFocus

        cusBehaviorRecommendations.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g1Options_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1Options.GotFocus

        cusBehaviorRecommendations.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g1OK_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1Ok.GotFocus

        cusBehaviorRecommendations.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g1Cancel_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1Cancel.GotFocus

        cusBehaviorRecommendations.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub Picfly1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Picfly1.GotFocus

        cusBehaviorRecommendations.ActionDisableSpellChkr(sender, e)

    End Sub

End Class
