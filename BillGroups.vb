Public Class BillGroups

    Friend WithEvents cusBehaviorBillGroups As cusBehaviorBillGroups


    Private Sub BillGroups_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load

        cusBehaviorBillGroups.ActionOnBillGroups_Load(sender, e)

    End Sub BillGroups_Load

    Private Sub DataGrid1_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid1.CurrentCellChanged

        cusBehaviorBillGroups.ActionOnDataGrid1_CurrentCellChanged(sender, e)

    End Sub
    Private Sub FormOK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormOK.Click
    Public Overrides Sub OnOkClick(ByVal e As System.EventArgs)

        cusBehaviorBillGroups.ActionOnOkClick(e)
        MyBase.OnOkClick(e)

    End Sub
    Private Sub FormCancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormCancel.Click
    Public Overrides Sub OnCancelClick(ByVal e As System.EventArgs)

        cusBehaviorBillGroups.ActionOnCancelClick(e)
        MyBase.OnCancelClick(e)

    End Sub
    Private Sub g1Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Insert.Click

        cusBehaviorBillGroups.ActionOn_g1Insert_Click(sender, e)

    End Sub

    Private Sub g1Ok_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1OK.Click

        cusBehaviorBillGroups.ActionOn_g1Ok_Click(sender, e)

    End Sub

    Private Sub g1Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Edit.Click

        cusBehaviorBillGroups.ActionOn_g1Edit_Click(sender, e)

    End Sub

    Private Sub g1Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Cancel.Click

        cusBehaviorBillGroups.ActionOn_g1Cancel_Click(sender, e)

    End Sub
    Private Sub g1Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Delete.Click

        cusBehaviorBillGroups.ActionOn_g1Delete_Click(sender, e)

    End Sub
    Private Sub g2Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g2Insert.Click

        cusBehaviorBillGroups.ActionOn_g2Insert_Click(sender, e)

    End Sub

    Private Sub g2OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g2Ok.Click

        cusBehaviorBillGroups.ActionOn_g2OK_Click(sender, e)

    End Sub

    Private Sub g2Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g2Cancel.Click

        cusBehaviorBillGroups.ActionOn_g2Cancel_Click(sender, e)

    End Sub

    Private Sub g2Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g2Edit.Click

        cusBehaviorBillGroups.ActionOn_g2Edit_Click(sender, e)

    End Sub
    Private Sub g2Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g2Delete.Click

        cusBehaviorBillGroups.ActionOn_g2Delete_Click(sender, e)

    End Sub

    Private Sub Combo1_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Combo1.SelectedIndexChanged

        cusBehaviorBillGroups.ActionOnCombo1_SelectedIndexChanged(sender, e)

    End Sub

    Private Sub Combo2_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Combo2.SelectedIndexChanged

        cusBehaviorBillGroups.ActionOnCombo2_SelectedIndexChanged(sender, e)

    End Sub

    Private Sub Combo3_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Combo3.SelectedIndexChanged

        cusBehaviorBillGroups.ActionOnCombo3_SelectedIndexChanged(sender, e)

    End Sub

    Private Sub Combo6_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Combo6.SelectedIndexChanged

        cusBehaviorBillGroups.ActionOnCombo6_SelectedIndexChanged(sender, e)

    End Sub

    Private Sub progtype_Combo_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles progtype_Combo.SelectedIndexChanged
        dsGroup.Tables(0).Rows(Me.DataGrid1.CurrentRowIndex)(12) = ProgTypeRay(Me.progtype_Combo.SelectedIndex)
    End Sub

    Private Sub Combo4_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Combo4.SelectedIndexChanged

        cusBehaviorBillGroups.ActionOnCombo4_SelectedIndexChanged(sender, e)

    End Sub

    Private Sub Combo5_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Combo5.SelectedIndexChanged

        cusBehaviorBillGroups.ActionOnCombo5_SelectedIndexChanged(sender, e)

    End Sub

    Private Sub Combo7_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Combo7.SelectedIndexChanged

        cusBehaviorBillGroups.ActionOnCombo7_SelectedIndexChanged(sender, e)

    End Sub

End Class

