Public Class Staff

    Friend WithEvents cusBehaviorStaff As cusBehaviorStaff

    Private Sub Staff_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load

        cusBehaviorStaff.ActionOnStaff_Load(sender, e)

    End Sub

    'Private Sub FormOK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormOK.Click
    Public Overrides Sub OnOkClick(ByVal e As System.EventArgs)

        cusBehaviorStaff.ActionOnOkClick(e)
        MyBase.OnOkClick(e)

    End Sub

    'Private Sub FormApply_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormApply.Click
    Public Overrides Sub OnApplyClick(ByVal e As System.EventArgs)

        cusBehaviorStaff.ActionOnApplyClick(e)

    End Sub

    'Private Sub FormCancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormCancel.Click
    Public Overrides Sub OnCancelClick(ByVal e As System.EventArgs)

        cusBehaviorStaff.ActionOnCancelClick(e)
        MyBase.OnCancelClick(e)

    End Sub

    Private Sub gInsert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles gInsert.Click

        cusBehaviorStaff.ActionOn_gInsert_Click(sender, e)

    End Sub

    Private Sub gEdit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles gEdit.Click

        cusBehaviorStaff.ActionOn_gEdit_Click(sender, e)

    End Sub
    Private Sub gDelete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles gDelete.Click

        cusBehaviorStaff.ActionOn_gDelete_Click(sender, e)

    End Sub

    Private Sub Check1_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Check1.CheckedChanged

        cusBehaviorStaff.ActionOnCheck1_CheckedChanged(sender, e)

    End Sub

    Private Sub Check2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Check2.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub Check2_Paint(ByVal sender As Object, ByVal e As System.Windows.Forms.PaintEventArgs) Handles Check2.Paint

        cusBehaviorStaff.ActionOnCheck2_Paint(sender, e)

    End Sub

    Private Sub Check2_CheckStateChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles Check2.CheckStateChanged

        cusBehaviorStaff.ActionOnCheck2_CheckStateChanged(sender, e)

    End Sub

    Private Sub BoolColumn_Paint(ByVal sender As Object, ByVal e As System.Windows.Forms.PaintEventArgs) Handles Check2.Paint

        cusBehaviorStaff.ActionOnBoolColumn_Paint(sender, e)

    End Sub

    Private Sub StaffGrid_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles StaffGrid.CurrentCellChanged

        cusBehaviorStaff.ActionOnStaffGrid_CurrentCellChanged(sender, e)

    End Sub

    Private Sub gOptions_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles gOptions.Click

        cusBehaviorStaff.ActionOn_gOptions_Click(sender, e)

    End Sub

    Private Sub Text1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Text1.GotFocus

        cusBehaviorStaff.ActionOnText1_GotFocus(sender, e)

    End Sub
    Private Sub Text1_LostFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Text1.LostFocus

        cusBehaviorStaff.ActionMakeFullName(sender, e)

    End Sub

    Private Sub Text2_GotFocus(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Text2.GotFocus

        cusBehaviorStaff.ActionOnText2_GotFocus(sender, e)

    End Sub

    Private Sub Text2_LostFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Text2.LostFocus

        cusBehaviorStaff.ActionMakeFullName(sender, e)

    End Sub

    Private Sub Text3_GotFocus(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Text3.GotFocus

        cusBehaviorStaff.ActionOnText3_GotFocus(sender, e)

    End Sub

    Private Sub Text3_LostFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Text3.LostFocus

        cusBehaviorStaff.ActionMakeFullName(sender, e)

    End Sub

    Private Sub Text4_GotFocus(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Text4.GotFocus

        cusBehaviorStaff.ActionOnText4_GotFocus(sender, e)

    End Sub

    Private Sub Text5_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Text5.GotFocus

        cusBehaviorStaff.ActionOnText5_GotFocus(sender, e)

    End Sub

    Private Sub Combo1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Combo1.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub Text6_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Text6.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub Text7_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Text7.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub Text8_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Text8.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub ComboBox1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles ComboBox1.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub ComboBox2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles ComboBox2.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub DateTimePicker1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles DateTimePicker1.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub DateTimePicker2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles DateTimePicker2.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub Text11_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Text11.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub ComboBox3_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles ComboBox3.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub Button1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Button1.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub NumericUpDown1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles NumericUpDown1.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub Text14_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Text14.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub Text15_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Text15.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub Text16_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Text16.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub Edit1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Edit1.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub Check1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Check1.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub StaffGrid_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles StaffGrid.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub gInsert_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles gInsert.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub gEdit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles gEdit.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub gDelete_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles gDelete.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub gOptions_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles gOptions.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub p2Text2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles p2Text2.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub p2Check1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles p2Check1.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub p2Check2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles p2Check2.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub p2Check3_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles p2Check3.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub p2Check4_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles p2Check4.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub p2Check5_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles p2Check5.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub p2Check6_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles p2Check6.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub p2Check7_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles p2Check7.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub p2Check8_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles p2Check8.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub p2Check9_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles p2Check9.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub p2Check10_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles p2Check10.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub p2Check11_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles p2Check11.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub p2Check12_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles p2Check12.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub p2Check13_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles p2Check13.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub p2Check14_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles p2Check14.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub p2Check15_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles p2Check15.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub p2Check16_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles p2Check16.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub p2Check17_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles p2Check17.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub p2Check18_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles p2Check18.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub p2Combo1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles p2Combo1.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub p2Combo2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles p2Combo2.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub p2Combo3_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles p2Combo3.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub p2Text1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles p2Text1.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub DataGrid2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid2.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub g2_Insert_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g2_Insert.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g2_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g2_Edit.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g2_Delete_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g2_Delete.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g2_Options_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g2_Options.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g2_Custom_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g2_Custom.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g2_OK_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g2_OK.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g2_Cancel_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g2_Cancel.GotFocus

        cusBehaviorStaff.ActionDisableSpellChkr(sender, e)

    End Sub
End Class

