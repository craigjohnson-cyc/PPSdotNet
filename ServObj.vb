
Public Class ServObj

    Friend WithEvents cusBehaviorServObj As cusBehaviorServObj
    Public origHeight As Integer = Me.Height
    Public origWidth As Integer = Me.Width


    Friend Sub SetBehaviorReference(ByVal oClass As cusBehaviorServObj)
        cusBehaviorServObj = oClass
    End Sub


    Private Sub ServObj_Load _
            (ByVal sender As System.Object,
             ByVal e As System.EventArgs) _
             Handles MyBase.Load

        'cusBehaviorServObj.ActionOnServObj_Load(sender, e)

    End Sub
    Private Sub check2_CheckedChanged _
            (ByVal sender As System.Object,
             ByVal e As System.EventArgs) _
             Handles check2.CheckedChanged

        cusBehaviorServObj.ActionOncheck2_CheckedChanged(sender, e)

    End Sub
    Private Sub DataGrid1_CurrentCellChanged _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles DataGrid1.CurrentCellChanged

        cusBehaviorServObj.ActionOnDataGrid1_CurrentCellChanged(sender, e)

    End Sub

    'Private Sub FormApply_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormApply.Click
    Public Overrides Sub OnApplyClick _
                        (ByVal e As System.EventArgs)

        cusBehaviorServObj.ActionOnApplyClick(e)

    End Sub

    'Private Sub FormOK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormOK.Click
    Public Overrides Sub OnOkClick _
                        (ByVal e As System.EventArgs)

        cusBehaviorServObj.ActionOnOkClick(e)
        MyBase.OnOkClick(e)

    End Sub

    'Private Sub FormCancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormCancel.Click
    Public Overrides Sub OnCancelClick _
                        (ByVal e As System.EventArgs)

        cusBehaviorServObj.ActionOnCancelClick(e)
        MyBase.OnCancelClick(e)

    End Sub
    Friend Sub g1Insert_Click _
            (ByVal sender As System.Object,
             ByVal e As System.EventArgs) _
             Handles g1Insert.Click

        cusBehaviorServObj.ActionOng1Insert_Click(sender, e)

    End Sub

    Private Sub g1OK_Click _
            (ByVal sender As System.Object,
             ByVal e As System.EventArgs) _
             Handles g1OK.Click

        cusBehaviorServObj.ActionOng1OK_Click(sender, e)

    End Sub

    Friend Sub g1Cancel_Click _
            (ByVal sender As System.Object,
             ByVal e As System.EventArgs) _
             Handles g1Cancel.Click

        cusBehaviorServObj.ActionOng1Cancel_Click(sender, e)

    End Sub

    Friend Sub g1Edit_Click _
            (ByVal sender As System.Object,
             ByVal e As System.EventArgs) _
             Handles g1Edit.Click

        cusBehaviorServObj.ActionOng1Edit_Click(sender, e)

    End Sub

    Friend Sub g1Delete_Click _
            (ByVal sender As System.Object,
             ByVal e As System.EventArgs) _
             Handles g1Delete.Click

        cusBehaviorServObj.ActionOng1Delete_Click(sender, e)

    End Sub

    Friend Sub g2Insert_Click _
            (ByVal sender As System.Object,
             ByVal e As System.EventArgs) _
             Handles g2Insert.Click

        cusBehaviorServObj.ActionOng2Insert_Click(sender, e)

    End Sub

    Friend Sub g2OK_Click _
            (ByVal sender As System.Object,
             ByVal e As System.EventArgs) _
             Handles g2OK.Click

        cusBehaviorServObj.ActionOng2OK_Click(sender, e)

    End Sub

    Friend Sub g2Cancel_Click _
            (ByVal sender As System.Object,
             ByVal e As System.EventArgs) _
             Handles g2Cancel.Click

        cusBehaviorServObj.ActionOng2Cancel_Click(sender, e)

    End Sub

    Friend Sub g2Edit_Click _
            (ByVal sender As System.Object,
             ByVal e As System.EventArgs) _
             Handles g2Edit.Click

        cusBehaviorServObj.ActionOng2Edit_Click(sender, e)

    End Sub

    Friend Sub g2Delete_Click _
            (ByVal sender As System.Object,
             ByVal e As System.EventArgs) _
             Handles g2Delete.Click

        cusBehaviorServObj.ActionOng2Delete_Click(sender, e)

    End Sub

    Private Sub soText1_TextChanged _
            (ByVal sender As System.Object,
             ByVal e As System.EventArgs) _
             Handles soText1.TextChanged
        Try
            cusBehaviorServObj.ActionOnsoText1_TextChanged(sender, e)
        Catch ex As Exception
            'no action taken
        End Try

    End Sub

    Private Sub soText1_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles soText1.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

        'if ""=trim(this.Value) and  glcustom_calif
        '   do form traindex with this
        '   this.Parent.text2.setFocus()
        'endif

    End Sub

    Private Sub soStart_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles soStart.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub soStart_Validating _
            (ByVal sender As Object,
             ByVal e As System.ComponentModel.CancelEventArgs) _
             Handles soStart.Validating

        cusBehaviorServObj.ActionOnsoStart_Validating(sender, e)

    End Sub

    Private Sub soTarget_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles soTarget.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub soTarget_ValueChanged _
            (ByVal sender As System.Object,
             ByVal e As System.EventArgs) _
             Handles soTarget.ValueChanged

        cusBehaviorServObj.ActionOnsoTarget_ValueChanged(sender, e)
    End Sub

    Private Sub soCompleted_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles soCompleted.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub soCompleted_Validating _
            (ByVal sender As Object,
             ByVal e As System.ComponentModel.CancelEventArgs) _
             Handles soCompleted.Validating

        cusBehaviorServObj.ActionOnsoCompleted_Validating(sender, e)

    End Sub

    Private Sub soResponsible_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles soResponsible.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub soResponsible_SelectedIndexChanged _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles soResponsible.SelectedIndexChanged

        cusBehaviorServObj.ActionOnsoResponsible_SelectedIndexChanged(sender, e)

    End Sub

    Private Sub soNotes_KeyPress _
            (ByVal sender As Object,
             ByVal e As System.Windows.Forms.KeyPressEventArgs) _
             Handles soNotes.KeyPress

        cusBehaviorServObj.ActionOnsoNotes_KeyPress(sender, e)

    End Sub

    Private Sub soCoversFrom_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles soCoversFrom.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub soCoversFrom_Validating _
            (ByVal sender As Object,
             ByVal e As System.ComponentModel.CancelEventArgs) _
             Handles soCoversFrom.Validating

        cusBehaviorServObj.ActionOnsoCoversFrom_Validating(sender, e)

    End Sub

    Private Sub soCoversThru_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles soCoversThru.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub soCoversThru_Validating _
            (ByVal sender As Object,
             ByVal e As System.ComponentModel.CancelEventArgs) _
             Handles soCoversThru.Validating

        cusBehaviorServObj.ActionOnsoCoversThru_Validating(sender, e)

    End Sub

    Private Sub DataGrid2_CurrentCellChanged _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles DataGrid2.CurrentCellChanged

        cusBehaviorServObj.ActionOnDataGrid2_CurrentCellChanged(sender, e)

    End Sub

    Private Sub tsTimeOut_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles tsTimeOut.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub tsTimeOut_LostFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles tsTimeOut.LostFocus

        cusBehaviorServObj.ActionOntsTimeOut_LostFocus(sender, e)

    End Sub

    Private Sub tsNoteDate_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles tsNoteDate.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub tsNoteDate_Validating _
            (ByVal sender As Object,
             ByVal e As System.ComponentModel.CancelEventArgs) _
             Handles tsNoteDate.Validating

        cusBehaviorServObj.ActionOntsNoteDate_Validating(sender, e)

    End Sub

    Private Sub tsCoversThrough_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles tsCoversThrough.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub tsCoversThrough_Validating _
            (ByVal sender As Object,
             ByVal e As System.ComponentModel.CancelEventArgs) _
             Handles tsCoversThrough.Validating

        cusBehaviorServObj.ActionOntsCoversThrough_Validating(sender, e)

    End Sub

    Private Sub soText2_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles soText2.GotFocus

        cusBehaviorServObj.ActionOnsoText2_GotFocus(sender, e)

    End Sub

    Private Sub soInstructions_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles soInstructions.GotFocus

        cusBehaviorServObj.ActionOnsoInstructions_GotFocus(sender, e)

    End Sub

    Private Sub soNotes_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles soNotes.GotFocus

        cusBehaviorServObj.ActionOnsoNotes_GotFocus(sender, e)

    End Sub

    Private Sub tsNotes_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles tsNotes.GotFocus

        cusBehaviorServObj.ActionOntsNotes_GotFocus(sender, e)

    End Sub

    Private Sub TabPage3_Click _
            (ByVal sender As System.Object,
             ByVal e As System.EventArgs) _
             Handles TabPage3.Click

        cusBehaviorServObj.ActionOnTabPage3_Click(sender, e)

    End Sub

    Private Sub p2Check2_CheckedChanged _
            (ByVal sender As System.Object,
             ByVal e As System.EventArgs) _
             Handles p2Check2.CheckedChanged

        cusBehaviorServObj.ActionOnp2Check2_CheckedChanged(sender, e)

    End Sub

    Private Sub ComboBox2_SelectedIndexChanged _
            (ByVal sender As System.Object,
             ByVal e As System.EventArgs) _
             Handles ComboBox2.SelectedIndexChanged

        cusBehaviorServObj.ActionOnComboBox2_SelectedIndexChanged(sender, e)

    End Sub

    Private Sub CheckBox1_CheckedChanged _
            (ByVal sender As System.Object,
             ByVal e As System.EventArgs) _
             Handles CheckBox1.CheckedChanged

        cusBehaviorServObj.ActionOnCheckBox1_CheckedChanged(sender, e)

    End Sub

    Private Sub p2Check3_CheckedChanged _
            (ByVal sender As System.Object,
             ByVal e As System.EventArgs) _
             Handles p2Check3.CheckedChanged

        cusBehaviorServObj.ActionOnp2Check3_CheckedChanged(sender, e)

    End Sub

    Private Sub provider_combo_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles provider_combo.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub provider_combo_SelectedIndexChanged _
            (ByVal sender As System.Object,
             ByVal e As System.EventArgs) _
             Handles provider_combo.SelectedIndexChanged

        cusBehaviorServObj.ActionOnProvider_Combo_SelectedIndexChanged(sender, e)

    End Sub

    Private Sub combo4_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles combo4.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub combo4_SelectedIndexChanged _
            (ByVal sender As System.Object,
             ByVal e As System.EventArgs) _
             Handles combo4.SelectedIndexChanged

        cusBehaviorServObj.ActionOnp2Combo4_SelectedIndexChanged(sender, e)

    End Sub

    Private Sub p3Combo1_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles p3Combo1.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub p3Combo1_SelectedIndexChanged _
            (ByVal sender As System.Object,
             ByVal e As System.EventArgs) _
             Handles p3Combo1.SelectedIndexChanged

        cusBehaviorServObj.ActionOnp3Combo1_SelectedIndexChanged(sender, e)

    End Sub

    Private Sub p3Combo2_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles p3Combo2.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub p3Combo2_SelectedIndexChanged _
            (ByVal sender As System.Object,
             ByVal e As System.EventArgs) _
             Handles p3Combo2.SelectedIndexChanged

        cusBehaviorServObj.ActionOnp3Combo2_SelectedIndexChanged(sender, e)

    End Sub

    Private Sub p3Combo3_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles p3Combo3.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub p3Combo3_SelectedIndexChanged _
            (ByVal sender As System.Object,
             ByVal e As System.EventArgs) _
             Handles p3Combo3.SelectedIndexChanged

        cusBehaviorServObj.ActionOnp3Combo3_SelectedIndexChanged(sender, e)

    End Sub

    Private Sub Button1_Click _
            (ByVal sender As System.Object,
             ByVal e As System.EventArgs) _
             Handles Button1.Click

        cusBehaviorServObj.ActionOnButton1_Click(sender, e)

    End Sub

    Private Sub Button2_Click _
            (ByVal sender As System.Object,
             ByVal e As System.EventArgs) _
             Handles Button2.Click

        cusBehaviorServObj.ActionOnButton2_Click(sender, e)

    End Sub

    Private Sub Combo2_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles Combo2.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub Combo2_SelectedIndexChanged _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles Combo2.SelectedIndexChanged

        cusBehaviorServObj.ActionOnCombo2_SelectedIndexChanged(sender, e)

    End Sub

    Private Sub p2Check1_CheckedChanged _
            (ByVal sender As System.Object,
             ByVal e As System.EventArgs) _
             Handles p2Check1.CheckedChanged

        cusBehaviorServObj.ActionOnp2Check1_CheckedChanged(sender, e)

    End Sub

    Private Sub p2Combo1_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles p2Combo1.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub p2Combo1_SelectedIndexChanged _
            (ByVal sender As System.Object,
             ByVal e As System.EventArgs) _
             Handles p2Combo1.SelectedIndexChanged

        cusBehaviorServObj.ActionOnp2Combo1_SelectedIndexChanged(sender, e)

    End Sub

    Private Sub p2Combo4_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles p2Combo4.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub p2Combo4_SelectedIndexChanged _
            (ByVal sender As System.Object,
             ByVal e As System.EventArgs) _
             Handles p2Combo4.SelectedIndexChanged

        cusBehaviorServObj.ActionOnp2Combo4_SelectedIndexChanged(sender, e)

    End Sub

    Private Sub tsWrittenBy_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles tsWrittenBy.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub tsWrittenBy_SelectedIndexChanged _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles tsWrittenBy.SelectedIndexChanged

        cusBehaviorServObj.ActionOntsWrittenBy_SelectedIndexChanged(sender, e)

    End Sub

    Private Sub progtype_Combo_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles progtype_Combo.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub progtype_Combo_SelectedIndexChanged _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles progtype_Combo.SelectedIndexChanged

        cusBehaviorServObj.ActionOnProgType_Combo_SelectedIndexChanged(sender, e)

    End Sub

    Private Sub progloc_combo_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles progloc_combo.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub progloc_combo_SelectedIndexChanged _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles progloc_combo.SelectedIndexChanged

        cusBehaviorServObj.ActionOnProgLoc_combo_SelectedIndexChanged(sender, e)

    End Sub

    Private Sub ru_combo_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles ru_combo.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub ru_combo_SelectedIndexChanged _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles ru_combo.SelectedIndexChanged

        cusBehaviorServObj.ActionOnRuCombo_SelectedIndexChanged(sender, e)

    End Sub

    Private Sub status_Combo_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles status_Combo.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub status_Combo_SelectedIndexChanged _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles status_Combo.SelectedIndexChanged

        cusBehaviorServObj.ActionOnStatus_Combo_SelectedIndexChanged(sender, e)

    End Sub

    Private Sub Combo3_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles Combo3.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub Combo3_SelectedIndexChanged _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles Combo3.SelectedIndexChanged

        cusBehaviorServObj.ActionOnCombo3_SelectedIndexChanged(sender, e)

    End Sub

    Private Sub p3Check1_CheckedChanged _
            (ByVal sender As System.Object,
             ByVal e As System.EventArgs) _
             Handles p3Check1.CheckedChanged

        cusBehaviorServObj.ActionOnp3Check1_CheckedChanged(sender, e)

    End Sub

    Private Sub DataGrid1_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles DataGrid1.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub g1Insert_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles g1Insert.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g1Edit_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles g1Edit.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g1Delete_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles g1Delete.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g1OK_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles g1OK.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g1Cancel_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles g1Cancel.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub DataGrid2_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles DataGrid2.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub g2Insert_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles g2Insert.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g2Edit_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles g2Edit.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g2Delete_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles g2Delete.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g2OK_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles g2OK.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g2Cancel_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles g2Cancel.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub soStatus_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles soStatus.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub Spinner1_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles Spinner1.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub soDiscipline_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles soDiscipline.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub check2_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles check2.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub check3_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles check3.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub p2Check1_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles p2Check1.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub DateTimePicker5_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles DateTimePicker5.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub p2Check2_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles p2Check2.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub tsTimeIn_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles tsTimeIn.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub tsUnits_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles tsUnits.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub p2Text6_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles p2Text6.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub DateTimePicker6_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles DateTimePicker6.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub p2Check3_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles p2Check3.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub p2Text7_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles p2Text7.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub HTextBox6_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles HTextBox6.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub p2Modi2_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles p2Modi2.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub p2Combo5_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles p2Combo5.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub p3Check1_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles p3Check1.GotFocus

        cusBehaviorServObj.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub title_Text_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles title_Text.GotFocus

        cusBehaviorServObj.ActionOnTitle_Text_GotFocus(sender, e)

    End Sub

    Private Sub subtitle_Text_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles subtitle_Text.GotFocus

        cusBehaviorServObj.ActionOnSubtitle_Text_GotFocus(sender, e)

    End Sub

    Private Sub DateTimePicker1_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles DateTimePicker1.GotFocus

        cusBehaviorServObj.ActionOnTitle_Text_GotFocus(sender, e)

    End Sub

    Private Sub DateTimePicker2_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles DateTimePicker2.GotFocus

        cusBehaviorServObj.ActionOnTitle_Text_GotFocus(sender, e)

    End Sub
    Private Sub Text1_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles Text1.GotFocus

        cusBehaviorServObj.ActionOnTitle_Text_GotFocus(sender, e)

    End Sub

    Private Sub Text2_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles Text2.GotFocus

        cusBehaviorServObj.ActionOnTitle_Text_GotFocus(sender, e)

    End Sub

    Private Sub Modi1_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles Modi1.GotFocus

        cusBehaviorServObj.ActionOnTitle_Text_GotFocus(sender, e)

    End Sub

    Private Sub p3Check2_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles p3Check2.GotFocus

        cusBehaviorServObj.ActionOnTitle_Text_GotFocus(sender, e)

    End Sub

    Private Sub Text4_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles Text4.GotFocus

        cusBehaviorServObj.ActionOnTitle_Text_GotFocus(sender, e)

    End Sub

    Private Sub Text12_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles Text12.GotFocus

        cusBehaviorServObj.ActionOnTitle_Text_GotFocus(sender, e)

    End Sub

    Private Sub Text3_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles Text3.GotFocus

        cusBehaviorServObj.ActionOnTitle_Text_GotFocus(sender, e)

    End Sub

    Private Sub Text5_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles Text5.GotFocus

        cusBehaviorServObj.ActionOnTitle_Text_GotFocus(sender, e)

    End Sub

    Private Sub Text7_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles Text7.GotFocus

        cusBehaviorServObj.ActionOnTitle_Text_GotFocus(sender, e)

    End Sub

    Private Sub Text8_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles Text8.GotFocus

        cusBehaviorServObj.ActionOnTitle_Text_GotFocus(sender, e)

    End Sub

    Private Sub HTextBox1_GotFocus _
            (ByVal sender As Object,
             ByVal e As System.EventArgs) _
             Handles HTextBox1.GotFocus

        cusBehaviorServObj.ActionOnHTextBox1_GotFocus(sender, e)

    End Sub
End Class
