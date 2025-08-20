Public Class AI

    Friend WithEvents cusBehaviorAI As cusBehaviorAI


    Public Sub AI_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load

        cusBehaviorAI.ActionOnAI_Load(sender, e)

    End Sub

    Public Sub DataGrid3_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid3.CurrentCellChanged

        cusBehaviorAI.ActionOnDataGrid3_CurrentCellChanged(sender, e)

    End Sub
    Public Sub g3Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g3Insert.Click

        cusBehaviorAI.ActionOng3Insert_Click(sender, e)

    End Sub

    Public Sub g3Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g3Edit.Click

        cusBehaviorAI.ActionOng3Edit_Click(sender, e)

    End Sub

    Public Sub g3Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g3Delete.Click

        cusBehaviorAI.ActionONg3Delete_Click(sender, e)

    End Sub

    Public Sub g3Ok_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g3OK.Click

        cusBehaviorAI.ActionOng3Ok_Click(sender, e)

    End Sub

    Public Sub g3Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g3Cancel.Click

        cusBehaviorAI.ActionOng3Cancel_Click(sender, e)

    End Sub

    Public Sub DataGrid1_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid1.CurrentCellChanged

        cusBehaviorAI.ActionOnDataGrid1_CurrentCellChanged(sender, e)

    End Sub

    Public Sub DataGrid2_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid2.CurrentCellChanged

        cusBehaviorAI.ActionOnDataGrid2_CurrentCellChanged(sender, e)

    End Sub
    Public Sub HTextBox7_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles HTextBox7.GotFocus

        cusBehaviorAI.ActionOnHTextBox7_GotFocus(sender, e)

    End Sub

    Public Sub TextBox1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles TextBox1.GotFocus

        cusBehaviorAI.ActionOnTextBox1_GotFocus(sender, e)

    End Sub

    Public Sub TextBox2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles TextBox2.GotFocus

        cusBehaviorAI.ActionOnTextBox2_GotFocus(sender, e)

    End Sub
    Public Sub CheckBox1_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles CheckBox1.CheckedChanged

        cusBehaviorAI.ActionOnCheckBox1_CheckedChanged(sender, e)

    End Sub

    Public Sub CheckBox2_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles CheckBox2.CheckedChanged

        cusBehaviorAI.ActionOnCheckBox2_CheckedChanged(sender, e)

    End Sub

    Public Sub g1Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Insert.Click

        cusBehaviorAI.ActionOng1Insert_Click(sender, e)

    End Sub

    Public Sub g1Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Edit.Click

        cusBehaviorAI.ActionOng1Edit_Click(sender, e)

    End Sub

    Public Sub g1Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Delete.Click

        cusBehaviorAI.ActionOng1Delete_Click(sender, e)

    End Sub

    Public Sub g1Ok_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Ok.Click

        cusBehaviorAI.ActionOng1Ok_Click(sender, e)

    End Sub

    Public Sub g1Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Cancel.Click

        cusBehaviorAI.ActionOng1Cancel_Click(sender, e)

    End Sub

    Public Sub g2Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g2Insert.Click

        cusBehaviorAI.ActionOng2Insert_Click(sender, e)

    End Sub

    Public Sub g2Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g2Edit.Click

        cusBehaviorAI.ActionOng2Edit_Click(sender, e)

    End Sub

    Public Sub g2Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g2Delete.Click

        cusBehaviorAI.ActionOng2Delete_Click(sender, e)

    End Sub

    Public Sub g2OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g2OK.Click

        cusBehaviorAI.ActionOng2OK_Click(sender, e)

    End Sub

    Public Sub g2Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g2Cancel.Click

        cusBehaviorAI.ActionOng2Cancel_Click(sender, e)

    End Sub
    Public Overrides Sub OnOkClick(ByVal e As System.EventArgs)

        cusBehaviorAI.ActionOnOkClick(e)
        MyBase.OnOkClick(e)

    End Sub

    'Public Sub FormApply_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormApply.Click
    Public Overrides Sub OnApplyClick(ByVal e As System.EventArgs)

        cusBehaviorAI.ActionOnFormApply_Click()
    End Sub

    'Public Sub FormCancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormCancel.Click
    Public Overrides Sub OnCancelClick(ByVal e As System.EventArgs)

        cusBehaviorAI.ActionOnCancelClick(e)
        MyBase.OnCancelClick(e)

    End Sub

    Public Sub g1Insert_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1Insert.GotFocus

        cusBehaviorAI.ActionDisableSpellChkr(sender, e)

    End Sub
    Public Sub g1Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1Edit.GotFocus

        cusBehaviorAI.ActionDisableSpellChkr(sender, e)

    End Sub
    Public Sub g1Delete_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1Delete.GotFocus

        cusBehaviorAI.ActionDisableSpellChkr(sender, e)

    End Sub
    Public Sub g1OK_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1Ok.GotFocus

        cusBehaviorAI.ActionDisableSpellChkr(sender, e)

    End Sub
    Public Sub g1Cancel_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1Cancel.GotFocus

        cusBehaviorAI.ActionDisableSpellChkr(sender, e)

    End Sub

    Public Sub ComboBox1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles ComboBox1.GotFocus

        cusBehaviorAI.ActionDisableSpellChkr(sender, e)

    End Sub

    Public Sub HTextBox1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles HTextBox1.GotFocus

        cusBehaviorAI.ActionDisableSpellChkr(sender, e)

    End Sub

    Public Sub HTextBox2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles HTextBox2.GotFocus

        cusBehaviorAI.ActionDisableSpellChkr(sender, e)

    End Sub
    Public Sub HTextBox3_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles HTextBox3.GotFocus

        cusBehaviorAI.ActionDisableSpellChkr(sender, e)

    End Sub

    Public Sub HTextBox4_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles HTextBox4.GotFocus

        cusBehaviorAI.ActionDisableSpellChkr(sender, e)

    End Sub
    Public Sub HTextBox5_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles HTextBox5.GotFocus

        cusBehaviorAI.ActionDisableSpellChkr(sender, e)

    End Sub

    Public Sub HTextBox6_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles HTextBox6.GotFocus

        cusBehaviorAI.ActionDisableSpellChkr(sender, e)

    End Sub

    Public Sub ComboBox2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles ComboBox2.GotFocus

        cusBehaviorAI.ActionDisableSpellChkr(sender, e)

    End Sub

    Public Sub ComboBox3_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles ComboBox3.GotFocus

        cusBehaviorAI.ActionDisableSpellChkr(sender, e)

    End Sub

    Public Sub DataGrid2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid2.GotFocus

        cusBehaviorAI.ActionDisableSpellChkr(sender, e)

    End Sub

    Public Sub g2Insert_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g2Insert.GotFocus

        cusBehaviorAI.ActionDisableSpellChkr(sender, e)

    End Sub
    Public Sub g2Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g2Edit.GotFocus

        cusBehaviorAI.ActionDisableSpellChkr(sender, e)

    End Sub
    Public Sub g2Delete_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g2Delete.GotFocus

        cusBehaviorAI.ActionDisableSpellChkr(sender, e)

    End Sub
    Public Sub g2Options_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g2Options.GotFocus

        cusBehaviorAI.ActionDisableSpellChkr(sender, e)

    End Sub
    Public Sub g2OK_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g2OK.GotFocus

        cusBehaviorAI.ActionDisableSpellChkr(sender, e)

    End Sub
    Public Sub g2Cancel_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g2Cancel.GotFocus

        cusBehaviorAI.ActionDisableSpellChkr(sender, e)

    End Sub

    Public Sub DataGrid3_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid3.GotFocus

        cusBehaviorAI.ActionDisableSpellChkr(sender, e)

    End Sub
    Public Sub g3Insert_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g3Insert.GotFocus

        cusBehaviorAI.ActionDisableSpellChkr(sender, e)

    End Sub
    Public Sub g3Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g3Edit.GotFocus

        cusBehaviorAI.ActionDisableSpellChkr(sender, e)

    End Sub
    Public Sub g3Delete_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g3Delete.GotFocus

        cusBehaviorAI.ActionDisableSpellChkr(sender, e)

    End Sub
    Public Sub g3OK_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g3OK.GotFocus

        cusBehaviorAI.ActionDisableSpellChkr(sender, e)

    End Sub
    Public Sub g3Cancel_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g3Cancel.GotFocus

        cusBehaviorAI.ActionDisableSpellChkr(sender, e)

    End Sub

    Public Sub PictureBox1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles PictureBox1.GotFocus

        cusBehaviorAI.ActionDisableSpellChkr(sender, e)

    End Sub

    Public Sub CheckBox1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles CheckBox1.GotFocus

        cusBehaviorAI.ActionDisableSpellChkr(sender, e)

    End Sub

    Public Sub CheckBox2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles CheckBox2.GotFocus

        cusBehaviorAI.ActionDisableSpellChkr(sender, e)

    End Sub
End Class
