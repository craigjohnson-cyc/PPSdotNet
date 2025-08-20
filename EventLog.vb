Public Class EventLog

    Friend WithEvents cusBehaviorEventLog As cusBehaviorEventLog


    Private Sub EventLog_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load

        cusBehaviorEventLog.ActionOnEventLog_Load(sender, e)

    End Sub

    Private Sub DataGrid1_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid1.CurrentCellChanged

        cusBehaviorEventLog.ActionOnDataGrid1_CurrentCellChanged(sender, e)

    End Sub

    Private Sub g1Ok_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Ok.Click

        cusBehaviorEventLog.ActionOn_g1Ok_Click(sender, e)

    End Sub

    Private Sub g1Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Cancel.Click

        cusBehaviorEventLog.ActionOn_g1Cancel_Click(sender, e)

    End Sub

    Private Sub g1Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Insert.Click

        cusBehaviorEventLog.ActionOn_g1Insert_Click(sender, e)

    End Sub

    Private Sub g1Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Edit.Click

        cusBehaviorEventLog.ActionOn_g1Edit_Click(sender, e)

    End Sub

    Private Sub g1Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Delete.Click

        cusBehaviorEventLog.ActionOn_g1Delete_Click(sender, e)

    End Sub

    Private Sub g1Options_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Options.Click

        cusBehaviorEventLog.ActionOn_g1Options_Click(sender, e)

    End Sub

    Private Sub g1Custom_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Custom.Click

        cusBehaviorEventLog.ActionOn_g1Custom_Click(sender, e)

    End Sub

    Private Sub EventDate_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles EventDate.GotFocus

        cusBehaviorEventLog.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub EventDate_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs) Handles EventDate.Validating

        cusBehaviorEventLog.ActionOnEventDate_Validating(sender, e)

    End Sub

    Private Sub DiscCombo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles DiscCombo.GotFocus

        cusBehaviorEventLog.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub DiscCombo_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles DiscCombo.SelectedIndexChanged

        cusBehaviorEventLog.ActionOnDiscCombo_SelectedIndexChanged(sender, e)

    End Sub

    Private Sub TimeOut_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles TimeOut.GotFocus

        cusBehaviorEventLog.ActionDisableSpellChkr(sender, e)

    End Sub


    Private Sub TimeOut_LostFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles TimeOut.LostFocus

        cusBehaviorEventLog.ActionOnTimeOut_LostFocus(sender, e)

    End Sub

    Private Sub g2Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g2Insert.Click

        cusBehaviorEventLog.ActionOn_g2Insert_Click(sender, e)

    End Sub

    Private Sub g2Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g2Edit.Click

        cusBehaviorEventLog.ActionOn_g2Edit_Click(sender, e)

    End Sub

    Private Sub g2Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g2Delete.Click

        cusBehaviorEventLog.ActionOn_g2Delete_Click(sender, e)

    End Sub

    Private Sub g2Ok_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g2Ok.Click

        cusBehaviorEventLog.ActionOn_g2Ok_Click(sender, e)

    End Sub

    Private Sub g2Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g2Cancel.Click

        cusBehaviorEventLog.ActionOn_g2Cancel_Click(sender, e)

    End Sub

    Private Sub DataGrid2_Navigate(ByVal sender As System.Object, ByVal ne As System.Windows.Forms.NavigateEventArgs) Handles DataGrid2.Navigate

        cusBehaviorEventLog.ActionOnDataGrid2_Navigate(sender, ne)

    End Sub
    Public Overrides Sub OnOkClick(ByVal e As System.EventArgs)

        cusBehaviorEventLog.ActionOnOkClick(e)
        MyBase.OnOkClick(e)

    End Sub

    'Private Sub FormApply_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormApply.Click
    Public Overrides Sub OnApplyClick(ByVal e As System.EventArgs)

        cusBehaviorEventLog.ActionOnApplyClick(e)

    End Sub

    'Private Sub FormCancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormCancel.Click
    Public Overrides Sub OnCancelClick(ByVal e As System.EventArgs)

        cusBehaviorEventLog.ActionOnCancelClick(e)
        MyBase.OnCancelClick(e)

    End Sub

    Private Sub DataGrid2_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid2.CurrentCellChanged

        cusBehaviorEventLog.ActionOnDataGrid2_CurrentCellChanged(sender, e)

    End Sub

    Private Sub DataGrid1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid1.GotFocus

        cusBehaviorEventLog.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub g1Insert_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1Insert.GotFocus

        cusBehaviorEventLog.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g1Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1Edit.GotFocus

        cusBehaviorEventLog.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g1Delete_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1Delete.GotFocus

        cusBehaviorEventLog.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g1Options_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1Options.GotFocus

        cusBehaviorEventLog.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g1Custom_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1Custom.GotFocus

        cusBehaviorEventLog.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g1OK_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1Ok.GotFocus

        cusBehaviorEventLog.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g1Cancel_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1Cancel.GotFocus

        cusBehaviorEventLog.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub DataGrid2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid2.GotFocus

        cusBehaviorEventLog.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub g2Insert_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g2Insert.GotFocus

        cusBehaviorEventLog.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g2Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g2Edit.GotFocus

        cusBehaviorEventLog.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g2Delete_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g2Delete.GotFocus

        cusBehaviorEventLog.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g2OK_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g2Ok.GotFocus

        cusBehaviorEventLog.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g2Cancel_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g2Cancel.GotFocus

        cusBehaviorEventLog.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub Text1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Text1.GotFocus

        cusBehaviorEventLog.ActionOnText1_GotFocus(sender, e)

    End Sub

    Private Sub Edit1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Edit1.GotFocus

        cusBehaviorEventLog.ActionOnEdit1_GotFocus(sender, e)
    End Sub

    Private Sub WriterCombo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles WriterCombo.GotFocus

        cusBehaviorEventLog.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub CatCombo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles CatCombo.GotFocus

        cusBehaviorEventLog.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub TimeIn_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles TimeIn.GotFocus

        cusBehaviorEventLog.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub EntryMade_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles EntryMade.GotFocus

        cusBehaviorEventLog.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub HTextBox4_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles HTextBox4.GotFocus

        cusBehaviorEventLog.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub PictureBox1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles PictureBox1.GotFocus

        cusBehaviorEventLog.ActionDisableSpellChkr(sender, e)

    End Sub
End Class
