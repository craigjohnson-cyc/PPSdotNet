Public Class BehavLib

    Friend WithEvents cusBehaviorBehavLib As cusBehaviorBehavLib

    Private Sub BehavLib_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load

        cusBehaviorBehavLib.ActionOnBehavLib_Load(sender, e)

    End Sub

    Private Sub g1Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Insert.Click

        cusBehaviorBehavLib.ActionOng1Insert_Click(sender, e)

    End Sub

    Private Sub g1Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Edit.Click

        cusBehaviorBehavLib.ActionOng1Edit_Click(sender, e)

    End Sub

    Private Sub g1Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Delete.Click

        cusBehaviorBehavLib.ActionOng1Delete_Click(sender, e)

    End Sub

    Private Sub g1Ok_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Ok.Click

        cusBehaviorBehavLib.ActionOng1Ok_Click(sender, e)

    End Sub

    Private Sub g1Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Cancel.Click

        cusBehaviorBehavLib.ActionOng1Cancel_Click(sender, e)

    End Sub

    Private Sub g2Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g2Insert.Click

        cusBehaviorBehavLib.ActionOng2Insert_Click(sender, e)

    End Sub

    Private Sub g2Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g2Edit.Click

        cusBehaviorBehavLib.ActionOng2Edit_Click(sender, e)

    End Sub

    Private Sub g2Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g2Delete.Click

        cusBehaviorBehavLib.ActionOng2Delete_Click(sender, e)

    End Sub

    Private Sub g2OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g2OK.Click

        cusBehaviorBehavLib.ActionOng2OK_Click(sender, e)

    End Sub

    Private Sub g2Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g2Cancel.Click

        cusBehaviorBehavLib.ActionOng2Cancel_Click(sender, e)

    End Sub

    Private Sub g3Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g3Insert.Click

        cusBehaviorBehavLib.ActionOng3Insert_Click(sender, e)

    End Sub

    Private Sub g3Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g3Edit.Click

        cusBehaviorBehavLib.ActionOng3Edit_Click(sender, e)

    End Sub

    Private Sub g3Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g3Delete.Click

        cusBehaviorBehavLib.ActionOng3Delete_Click(sender, e)

    End Sub

    Private Sub g3OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g3OK.Click

        cusBehaviorBehavLib.ActionOng3OK_Click(sender, e)

    End Sub

    Private Sub g3Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g3Cancel.Click

        cusBehaviorBehavLib.ActionOng3Cancel_Click(sender, e)

    End Sub

    Private Sub g4Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g4Insert.Click

        cusBehaviorBehavLib.ActionOng4Insert_Click(sender, e)

    End Sub

    Private Sub g4Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g4Edit.Click

        cusBehaviorBehavLib.ActionOng4Edit_Click(sender, e)

    End Sub

    Private Sub g4Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g4Delete.Click

        cusBehaviorBehavLib.ActionOng4Delete_Click(sender, e)

    End Sub

    Private Sub g4OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g4OK.Click

        cusBehaviorBehavLib.ActionOng4OK_Click(sender, e)

    End Sub

    Private Sub g4Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g4Cancel.Click

        cusBehaviorBehavLib.ActionOng4Cancel_Click(sender, e)

    End Sub

    Private Sub FormApply_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormApply.Click
    Public Overrides Sub OnApplyClick(ByVal e As System.EventArgs)

        cusBehaviorBehavLib.ActionOnApplyClick(e)

    End Sub

    Private Sub FormOK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormOK.Click
    Public Overrides Sub OnOkClick(ByVal e As System.EventArgs)

        cusBehaviorBehavLib.ActionOnOkClick(e)
        MyBase.OnOkClick(e)

    End Sub

    Private Sub FormCancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormCancel.Click
    Public Overrides Sub OnCancelClick(ByVal e As System.EventArgs)

        cusBehaviorBehavLib.ActionOnCancelClick(e)
        MyBase.OnCancelClick(e)

    End Sub

    Private Sub Edit1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Edit1.GotFocus

        cusBehaviorBehavLib.ActionOnEdit1_GotFocus(sender, e)

    End Sub
    Private Sub HTextBox1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles HTextBox1.GotFocus

        cusBehaviorBehavLib.ActionOnHTextBox1_GotFocus(sender, e)

    End Sub

    Private Sub HTextBox2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles HTextBox2.GotFocus

        cusBehaviorBehavLib.ActionOnHTextBox2_GotFocus(sender, e)

    End Sub

    Private Sub Text1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Text1.GotFocus

        cusBehaviorBehavLib.ActionOnText1_GotFocus(sender, e)

    End Sub

    Private Sub HTextBox3_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles HTextBox3.GotFocus

        cusBehaviorBehavLib.ActionOnHTextBox3_GotFocus(sender, e)

    End Sub

    Private Sub HTextBox4_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles HTextBox4.GotFocus

        cusBehaviorBehavLib.ActionOnHTextBox4_GotFocus(sender, e)

    End Sub

    Private Sub DataGrid1_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid1.CurrentCellChanged

        cusBehaviorBehavLib.ActionOnDataGrid1_CurrentCellChanged(sender, e)

    End Sub

    Private Sub DataGrid2_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid2.CurrentCellChanged

        cusBehaviorBehavLib.ActionOnDataGrid2_CurrentCellChanged(sender, e)

    End Sub

    Private Sub DataGrid3_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid3.CurrentCellChanged

        cusBehaviorBehavLib.ActionOnDataGrid3_CurrentCellChanged(sender, e)

    End Sub

    Private Sub DataGrid4_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid4.CurrentCellChanged

        cusBehaviorBehavLib.ActionOnDataGrid4_CurrentCellChanged(sender, e)

    End Sub

    Private Sub DataGrid1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid1.GotFocus

        cusBehaviorBehavLib.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g1Insert_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1Insert.GotFocus

        cusBehaviorBehavLib.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g1Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1Edit.GotFocus

        cusBehaviorBehavLib.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g1Delete_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1Delete.GotFocus

        cusBehaviorBehavLib.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g1OK_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1Ok.GotFocus

        cusBehaviorBehavLib.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g1Cancel_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1Cancel.GotFocus

        cusBehaviorBehavLib.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub DataGrid2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid2.GotFocus

        cusBehaviorBehavLib.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g2Insert_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g2Insert.GotFocus

        cusBehaviorBehavLib.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g2Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g2Edit.GotFocus

        cusBehaviorBehavLib.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g2Delete_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g2Delete.GotFocus

        cusBehaviorBehavLib.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g2OK_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g2OK.GotFocus

        cusBehaviorBehavLib.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g2Cancel_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g2Cancel.GotFocus

        cusBehaviorBehavLib.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub DataGrid3_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid3.GotFocus

        cusBehaviorBehavLib.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g3Insert_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g3Insert.GotFocus

        cusBehaviorBehavLib.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g3Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g3Edit.GotFocus

        cusBehaviorBehavLib.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g3Delete_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g3Delete.GotFocus

        cusBehaviorBehavLib.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g3OK_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g3OK.GotFocus

        cusBehaviorBehavLib.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g3Cancel_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g3Cancel.GotFocus

        cusBehaviorBehavLib.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub DataGrid4_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid4.GotFocus

        cusBehaviorBehavLib.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g4Insert_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g4Insert.GotFocus

        cusBehaviorBehavLib.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g4Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g4Edit.GotFocus

        cusBehaviorBehavLib.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g4Delete_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g4Delete.GotFocus

        cusBehaviorBehavLib.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g4OK_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g4OK.GotFocus

        cusBehaviorBehavLib.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g4Cancel_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g4Cancel.GotFocus

        cusBehaviorBehavLib.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub Check1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Check1.GotFocus

        cusBehaviorBehavLib.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub Check2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Check2.GotFocus

        cusBehaviorBehavLib.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub Check3_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Check3.GotFocus

        cusBehaviorBehavLib.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub Check4_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Check4.GotFocus

        cusBehaviorBehavLib.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub CheckBox1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles CheckBox1.GotFocus

        cusBehaviorBehavLib.ActionDisableSpellChkr(sender, e)

    End Sub
End Class
