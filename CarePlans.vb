Public Class CarePlans

    Friend WithEvents cusBehaviorCarePlans As cusBehaviorCarePlans


    Private Sub CarePlans_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load

        cusBehaviorCarePlans.ActionOnCarePlans_Load(sender, e)

    End Sub

    Private Sub DataGrid1_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid1.CurrentCellChanged

        cusBehaviorCarePlans.ActionOnDataGrid1_CurrentCellChanged(sender, e)

    End Sub
    Public Sub g1Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Insert.Click

        cusBehaviorCarePlans.ActionOn_g1Insert_Click(sender, e)

    End Sub

    Public Sub g1Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Edit.Click

        cusBehaviorCarePlans.ActionOn_g1Edit_Click(sender, e)

    End Sub

    Public Sub g1Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Delete.Click

        cusBehaviorCarePlans.ActionOn_g1Delete_Click(sender, e)

    End Sub

    Public Sub g1Ok_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Ok.Click

        cusBehaviorCarePlans.ActionOn_g1Ok_Click(sender, e)

    End Sub

    Public Sub g1Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1Cancel.Click

        cusBehaviorCarePlans.ActionOn_g1Cancel_Click(sender, e)

    End Sub

    Private Sub FormApply_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormApply.Click
    Public Overrides Sub OnApplyClick(ByVal e As System.EventArgs)

        cusBehaviorCarePlans.ActionOnApplyClick(e)

    End Sub

    Private Sub FormOK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormOK.Click
    Public Overrides Sub OnOkClick(ByVal e As System.EventArgs)

        cusBehaviorCarePlans.ActionOnOkClick(e)
        MyBase.OnOkClick(e)

    End Sub

    Private Sub FormCancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormCancel.Click
    Public Overrides Sub OnCancelClick(ByVal e As System.EventArgs)

        cusBehaviorCarePlans.ActionOnCancelClick(e)
        MyBase.OnCancelClick(e)

    End Sub
    Public Sub DataGrid1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid1.GotFocus

        cusBehaviorCarePlans.ActionOnDisableSpellChkr(sender, e)

    End Sub

    Public Sub g1Insert_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1Insert.GotFocus

        cusBehaviorCarePlans.ActionOnDisableSpellChkr(sender, e)

    End Sub
    Public Sub g1Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1Edit.GotFocus

        cusBehaviorCarePlans.ActionOnDisableSpellChkr(sender, e)

    End Sub
    Public Sub g1Delete_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1Delete.GotFocus

        cusBehaviorCarePlans.ActionOnDisableSpellChkr(sender, e)

    End Sub
    Public Sub g1OK_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1Ok.GotFocus

        cusBehaviorCarePlans.ActionOnDisableSpellChkr(sender, e)

    End Sub
    Public Sub g1Cancel_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1Cancel.GotFocus

        cusBehaviorCarePlans.ActionOnDisableSpellChkr(sender, e)

    End Sub

    Public Sub StartDate_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles StartDate.GotFocus

        cusBehaviorCarePlans.ActionOnDisableSpellChkr(sender, e)

    End Sub

    Public Sub EndDate_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles EndDate.GotFocus
        MyBase.btnSpellChkr.Enabled = False
    End Sub

    Public Sub CompDate_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles CompDate.GotFocus

        cusBehaviorCarePlans.ActionOnDisableSpellChkr(sender, e)

    End Sub

    Public Sub Combo1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Combo1.GotFocus

        cusBehaviorCarePlans.ActionOnDisableSpellChkr(sender, e)

    End Sub

    Public Sub Edit6_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Edit6.GotFocus

        cusBehaviorCarePlans.ActionOnEdit6_GotFocus(sender, e)

    End Sub

    Public Sub Edit1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Edit1.GotFocus

        cusBehaviorCarePlans.ActionOnEdit1_GotFocus(sender, e)

    End Sub

    Public Sub Edit2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Edit2.GotFocus

        cusBehaviorCarePlans.ActionOnEdit2_GotFocus(sender, e)

    End Sub

    Public Sub Edit3_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Edit3.GotFocus

        cusBehaviorCarePlans.ActionOnEdit3_GotFocus(sender, e)

    End Sub

    Public Sub Edit4_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Edit4.GotFocus

        cusBehaviorCarePlans.ActionOnEdit4_GotFocus(sender, e)

    End Sub

    Public Sub Edit5_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Edit5.GotFocus

        cusBehaviorCarePlans.ActionOnEdit5_GotFocus(sender, e)

    End Sub

    Public Sub ConditionList_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles ConditionList.GotFocus

        cusBehaviorCarePlans.ActionOnDisableSpellChkr(sender, e)

    End Sub

    Public Sub DiseaseList_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles DiseaseList.GotFocus

        cusBehaviorCarePlans.ActionOnDisableSpellChkr(sender, e)

    End Sub

    Public Sub PlanningList_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles PlanningList.GotFocus

        cusBehaviorCarePlans.ActionOnDisableSpellChkr(sender, e)

    End Sub

    Public Sub IntervList_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles IntervList.GotFocus

        cusBehaviorCarePlans.ActionOnDisableSpellChkr(sender, e)

    End Sub

    Public Sub Button1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Button1.GotFocus

        cusBehaviorCarePlans.ActionOnDisableSpellChkr(sender, e)

    End Sub
End Class
