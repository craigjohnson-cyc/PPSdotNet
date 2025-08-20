Public Class CliScres
    Public origHeight As Integer = Me.Height
    Public origWidth As Integer = Me.Width

    Friend WithEvents cusBehaviorCliScres As cusBehaviorCliScres
    Friend Sub SetBehaviorReference(ByVal oClass As cusBehaviorCliScres)
        cusBehaviorCliScres = oClass
    End Sub

    Private Sub CliScres_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load

        'cusBehaviorCliScres.ActionOnCliScres_Load(sender, e)

    End Sub

    Private Sub Contacts_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Contacts.Click

        cusBehaviorCliScres.ActionOnContacts_Click(sender, e)

    End Sub
    Private Sub Form1_Layout(ByVal sender As Object, ByVal e As System.Windows.Forms.LayoutEventArgs) Handles MyBase.Layout

        cusBehaviorCliScres.ActionOnForm1_Layout(sender, e)

    End Sub

    Private Sub cliname_Text1_LostFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles cliname_Text1.LostFocus

        cusBehaviorCliScres.ActionOn_cliname_Text1_LostFocus(sender, e)

    End Sub

    Private Sub cliname_Text2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles cliname_Text2.GotFocus

        cusBehaviorCliScres.ActionOn_cliname_Text2_GotFocus(sender, e)

    End Sub

    Private Sub cliname_Text2_LostFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles cliname_Text2.LostFocus

        cusBehaviorCliScres.ActionOn_cliname_Text2_LostFocus(sender, e)

    End Sub

    Private Sub cliname_Text3_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles cliname_Text3.GotFocus

        cusBehaviorCliScres.ActionOn_cliname_Text3_GotFocus(sender, e)

    End Sub

    Private Sub cliname_Text3_LostFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles cliname_Text3.LostFocus

        cusBehaviorCliScres.ActionOn_cliname_Text3_LostFocus(sender, e)

    End Sub

    Private Sub sex_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles sex_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub sex_Combo_SelectedValueChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles sex_Combo.SelectedValueChanged

        cusBehaviorCliScres.ActionOn_sex_Combo_SelectedValueChanged(sender, e)

    End Sub

    Private Sub clino_Text_LostFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles clino_Text.LostFocus

        cusBehaviorCliScres.ActionOn_clino_Text_LostFocus(sender, e)

    End Sub

    Private Sub clino_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles clino_Text.GotFocus

        cusBehaviorCliScres.ActionOn_clino_Text_GotFocus(sender, e)

    End Sub

    Private Sub clino_Text_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs) Handles clino_Text.Validating

        cusBehaviorCliScres.ActionOn_clino_Text_Validating(sender, e)

    End Sub

    Private Sub Button2_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button2.Click

        cusBehaviorCliScres.ActionOnButton2_Click(sender, e)

    End Sub

    Private Sub Button1_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button1.Click

        cusBehaviorCliScres.ActionOnButton1_Click(sender, e)

    End Sub

    Private Sub Check1_CheckStateChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles Check1.CheckStateChanged

        cusBehaviorCliScres.ActionOnCheck1_CheckStateChanged(sender, e)

    End Sub
    'Private Sub FormApply_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormApply.Click
    Public Overrides Sub OnApplyClick(ByVal e As System.EventArgs)

        '*'cusBehaviorCliScres.ActionOnApplyClick(e)

    End Sub

    'Private Sub FormCancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormCancel.Click
    Public Overrides Sub OnCancelClick(ByVal e As System.EventArgs)

        '*'cusBehaviorCliScres.ActionOnCancelClick(e)
        MyBase.OnCancelClick(e)

    End Sub

    'Private Sub FormOK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles FormOK.Click
    Public Overrides Sub OnOkClick(ByVal e As System.EventArgs)

        '*'cusBehaviorCliScres.ActionOnOkClick(e)
        MyBase.OnOkClick(e)

    End Sub

    Private Sub Contacts_Enter(ByVal sender As Object, ByVal e As System.EventArgs) Handles Contacts.Enter

        cusBehaviorCliScres.ActionOnContacts_Enter(sender, e)

    End Sub

    Private Sub TabControl1_SelectedIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles TabControl1.SelectedIndexChanged

        cusBehaviorCliScres.ActionOnTabControl1_SelectedIndexChanged(sender, e)

    End Sub

    Private Sub DataGrid1_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid1.CurrentCellChanged

        cusBehaviorCliScres.ActionOnDataGrid1_CurrentCellChanged(sender, e)

    End Sub
    Private Sub DataGrid2_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid2.CurrentCellChanged

        cusBehaviorCliScres.ActionOnDataGrid2_CurrentCellChanged(sender, e)

    End Sub

    Private Sub CliScres_Activated(ByVal sender As Object, ByVal e As System.EventArgs) Handles MyBase.Activated

        cusBehaviorCliScres.ActionOnCliScres_Activated(sender, e)

    End Sub

    Private Sub Command1_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Command1.Click

        cusBehaviorCliScres.ActionOnCommand1_Click(sender, e)

    End Sub


    Private Sub Button3_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button3.Click

        cusBehaviorCliScres.ActionOnButton3_Click(sender, e)

    End Sub

    Private Sub Button4_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button4.Click

        cusBehaviorCliScres.ActionOnButton4_Click(sender, e)

    End Sub

    Private Sub ComboBox1_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles ComboBox1.SelectedIndexChanged

        cusBehaviorCliScres.ActionOnComboBox1_SelectedIndexChanged(sender, e)

    End Sub

    Private Sub ComboBox2_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles ComboBox2.SelectedIndexChanged

        cusBehaviorCliScres.ActionOnComboBox2_SelectedIndexChanged(sender, e)

    End Sub

    Private Sub ComboBox3_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles ComboBox3.SelectedIndexChanged

        cusBehaviorCliScres.ActionOnComboBox3_SelectedIndexChanged(sender, e)

    End Sub

    Private Sub ComboBox4_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles ComboBox4.SelectedIndexChanged

        cusBehaviorCliScres.ActionOnComboBox4_SelectedIndexChanged(sender, e)

    End Sub

    Private Sub cliname_Text1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles cliname_Text1.GotFocus

        cusBehaviorCliScres.ActionOn_cliname_Text1_GotFocus(sender, e)

    End Sub

    Private Sub g2Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g2Insert.Click

        cusBehaviorCliScres.ActionOn_g2Insert_Click(sender, e)

    End Sub

    Private Sub g2OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g2OK.Click

        cusBehaviorCliScres.ActionOn_g2OK_Click(sender, e)

    End Sub

    Friend Sub g2Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g2Cancel.Click

        cusBehaviorCliScres.ActionOn_g2Cancel_Click(sender, e)

    End Sub

    Private Sub g2Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g2Edit.Click

        cusBehaviorCliScres.ActionOn_g2Edit_Click(sender, e)

    End Sub

    Private Sub g2Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g2Delete.Click

        cusBehaviorCliScres.ActionOn_g2Delete_Click(sender, e)

    End Sub

    Private Sub provider_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles provider_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub provider_Combo_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs) Handles provider_Combo.Validating

        cusBehaviorCliScres.ActionOnProvider_Combo_Validating(sender, e)

    End Sub

    Private Sub ru_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles ru_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub ru_Combo_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs) Handles ru_Combo.Validating

        cusBehaviorCliScres.ActionOn_ru_Combo_Validating(sender, e)

    End Sub

    Private Sub progloc_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles progloc_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub progloc_Combo_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs) Handles progloc_Combo.Validating

        cusBehaviorCliScres.ActionOnProgloc_Combo_Validating(sender, e)

    End Sub

    Private Sub status_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles status_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub status_Combo_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs) Handles status_Combo.Validating

        cusBehaviorCliScres.ActionOnStatus_Combo_Validating(sender, e)

    End Sub

    Private Sub progtype_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles progtype_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub progtype_Combo_Validating(ByVal sender As Object, ByVal e As System.ComponentModel.CancelEventArgs) Handles progtype_Combo.Validating

        cusBehaviorCliScres.ActionOnProgtype_Combo_Validating(sender, e)

    End Sub

    Private Sub g1Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1_Insert.Click

        cusBehaviorCliScres.ActionOn_g1Insert_Click(sender, e)

    End Sub

    Private Sub g1Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1_Edit.Click

        cusBehaviorCliScres.ActionOn_g1Edit_Click(sender, e)

    End Sub

    Private Sub g1Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1_Delete.Click

        cusBehaviorCliScres.ActionOn_g1Delete_Click(sender, e)

    End Sub

    Private Sub g1OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1_OK.Click

        cusBehaviorCliScres.ActionOn_g1OK_Click(sender, e)

    End Sub

    Private Sub g1Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1_Cancel.Click

        cusBehaviorCliScres.ActionOn_g1Cancel_Click(sender, e)

    End Sub
    Private Sub g4_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g4_Insert.Click

        cusBehaviorCliScres.ActionOn_g4_Insert_Click(sender, e)

    End Sub

    Private Sub g4_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g4_Edit.Click

        cusBehaviorCliScres.ActionOn_g4_Edit_Click(sender, e)

    End Sub

    Private Sub g4_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g4_Delete.Click

        cusBehaviorCliScres.ActionOn_g4_Delete_Click(sender, e)

    End Sub

    Private Sub g4_OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g4_OK.Click

        cusBehaviorCliScres.ActionOn_g4_OK_Click(sender, e)

    End Sub

    Public Sub g4_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g4_Cancel.Click

        cusBehaviorCliScres.ActionOn_g4_Cancel_Click(sender, e)

    End Sub

    Private Sub g5_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g5_Insert.Click

        cusBehaviorCliScres.ActionOn_g5_Insert_Click(sender, e)

    End Sub

    Private Sub g5_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g5_Edit.Click

        cusBehaviorCliScres.ActionOn_g5_Edit_Click(sender, e)

    End Sub

    Private Sub g5_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g5_Delete.Click

        cusBehaviorCliScres.ActionOn_g5_Delete_Click(sender, e)

    End Sub

    Private Sub g5_OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g5_OK.Click

        cusBehaviorCliScres.ActionOn_g5_OK_Click(sender, e)

    End Sub

    Private Sub g5_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g5_Cancel.Click

        cusBehaviorCliScres.ActionOn_g5_Cancel_Click(sender, e)

    End Sub

    Private Sub g6_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g6_Insert.Click

        cusBehaviorCliScres.ActionOn_g6_Insert_Click(sender, e)

    End Sub

    Private Sub g6_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g6_Edit.Click

        cusBehaviorCliScres.ActionOn_g6_Edit_Click(sender, e)

    End Sub

    Private Sub g6_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g6_Delete.Click

        cusBehaviorCliScres.ActionOn_g6_Delete_Click(sender, e)

    End Sub

    Private Sub g6_OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g6_OK.Click

        cusBehaviorCliScres.ActionOn_g6_OK_Click(sender, e)

    End Sub

    Private Sub g6_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g6_Cancel.Click

        cusBehaviorCliScres.ActionOn_g6_Cancel_Click(sender, e)

    End Sub

    Private Sub g7_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g7_Insert.Click

        cusBehaviorCliScres.ActionOn_g7_Insert_Click(sender, e)

    End Sub

    Private Sub g7_Edit_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g7_Edit.Click

        cusBehaviorCliScres.ActionOn_g7_Edit_Click(sender, e)

    End Sub

    Private Sub g7_Delete_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g7_Delete.Click

        cusBehaviorCliScres.ActionOn_g7_Delete_Click(sender, e)

    End Sub

    Private Sub g7_OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g7_OK.Click

        cusBehaviorCliScres.ActionOn_g7_OK_Click(sender, e)

    End Sub

    Private Sub g7_Cancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g7_Cancel.Click

        cusBehaviorCliScres.ActionOn_g7_Cancel_Click(sender, e)

    End Sub

    Private Sub objno_Combo_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles objno_Combo.SelectedIndexChanged

        cusBehaviorCliScres.ActionOn_objno_Combo_SelectedIndexChanged(sender, e)

    End Sub

    Private Sub ssn_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles ssn_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub address1_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles address1_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub address2_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles address2_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub city_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles city_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub state_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles state_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub zip_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles zip_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub maid_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles maid_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub hphone_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles hphone_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub wphone_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles wphone_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub marital_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles marital_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub Text15_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Text15.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub cli_dob_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles cli_dob_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub Check1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Check1.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub Text4_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Text4.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub PictureFileName_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles PictureFileName.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub Button1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Button1.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub Button2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Button2.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub race_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles race_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub Text23_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Text23.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub Text24_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Text24.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub Text25_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Text25.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub Text26_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Text26.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub admiss_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles admiss_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub countyleg_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles countyleg_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub countybirth_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles countybirth_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub caseman_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles caseman_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub excaseman_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles excaseman_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub locat_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles locat_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub dayprog_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles dayprog_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub medicare_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles medicare_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub medicaid_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles medicaid_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub Text5_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Text5.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub lastpdp_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles lastpdp_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub nextpdp_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles nextpdp_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub assisdev_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles assisdev_Edit.GotFocus

        cusBehaviorCliScres.ActionOnAssisdev_Edit_GotFocus(sender, e)

    End Sub

    Private Sub langus_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles langus_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub commlvle_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles commlvle_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub commmode_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles commmode_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub commlvlr_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles commlvlr_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub commodr_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles commodr_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub mentfunc_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles mentfunc_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub adapfunc_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles adapfunc_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub mobility_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles mobility_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub mobassist_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles mobassist_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub armhand_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles armhand_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub vocaskills_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles vocaskills_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub adaptdev_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles adaptdev_Edit.GotFocus

        cusBehaviorCliScres.ActionOnAdaptdev_Edit_GotFocus(sender, e)

    End Sub

    Private Sub langspok_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles langspok_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub educalvl_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles educalvl_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub social_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles social_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub transfer_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles transfer_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub toilet_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles toilet_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub eating_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles eating_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub meal_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles meal_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub bathing_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles bathing_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub dressing_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles dressing_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub grooming_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles grooming_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub DataGrid2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid2.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub g2Insert_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g2Insert.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g2Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g2Edit.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g2Delete_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g2Delete.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g2OK_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g2OK.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g2Cancel_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g2Cancel.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub title_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles title_Text.GotFocus

        cusBehaviorCliScres.ActionOnTitle_Text_GotFocus(sender, e)

    End Sub

    Private Sub subtitle_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles subtitle_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub supp_start_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles supp_start.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub supp_endd_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles supp_endd.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub reascomp_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles reascomp_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub code1_contact_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles code1_contact_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub code2_phone_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles code2_phone_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub code3_othrinfo_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles code3_othrinfo_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub supp_resp_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles supp_resp_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub supp_notes_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles supp_notes_Edit.GotFocus

        cusBehaviorCliScres.ActionOnSupp_notes_Edit_GotFocus(sender, e)

    End Sub

    Private Sub mr_Check_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles mr_Check.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub dd_Check_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles dd_Check.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub pd_Check_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles pd_Check.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub hr24_check_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles hr24_check.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub dental_edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles dental_edit.GotFocus

        cusBehaviorCliScres.ActionOnDental_edit_GotFocus(sender, e)

    End Sub

    Private Sub gen_diag_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles gen_diag_Edit.GotFocus

        cusBehaviorCliScres.ActionOnGen_diag_Edit_GotFocus(sender, e)

    End Sub

    Private Sub allerg_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles allerg_Edit.GotFocus

        cusBehaviorCliScres.ActionOnAllerg_Edit_GotFocus(sender, e)

    End Sub

    Private Sub height_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles height_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub complexion_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles complexion_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub vision_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles vision_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub seizure_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles seizure_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub weight_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles weight_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub eye_color_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles eye_color_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub hearing_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles hearing_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub health_phys_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles health_phys_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub Command1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Command1.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub hair_color_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles hair_color_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub health_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles health_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub blood_type_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles blood_type_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub med_alert_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles med_alert_Edit.GotFocus

        cusBehaviorCliScres.ActionOnMed_adapt_Edit_GotFocus(sender, e)

    End Sub

    Private Sub med_adapt_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles med_adapt_Edit.GotFocus

        cusBehaviorCliScres.ActionOnMed_adapt_Edit_GotFocus(sender, e)

    End Sub

    Private Sub diet_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles diet_Edit.GotFocus

        cusBehaviorCliScres.ActionOnDiet_Edit_GotFocus(sender, e)

    End Sub

    Private Sub id_marks_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles id_marks_Edit.GotFocus

        cusBehaviorCliScres.ActionOnId_marks_Edit_GotFocus(sender, e)

    End Sub

    Private Sub hurt_self_freq_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles hurt_self_freq_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub hurt_othr_freq_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles hurt_othr_freq_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub dest_prop_freq_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles dest_prop_freq_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub disr_beh_freq_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles disr_beh_freq_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub rept_freq_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles rept_freq_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub off_freq_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles off_freq_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub wib_freq_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles wib_freq_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub uncoop_freq_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles uncoop_freq_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub wander_freq_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles wander_freq_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub pica_freq_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles pica_freq_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub hurt_self__sev_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles hurt_self__sev_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub hurt_othr_sev_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles hurt_othr_sev_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub dest_prop_sev_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles dest_prop_sev_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub disr_beh_sev_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles disr_beh_sev_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub rept_sev_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles rept_sev_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub off_sev_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles off_sev_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub wib_sev_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles wib_sev_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub uncoop_sev_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles uncoop_sev_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub wander_sev_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles wander_sev_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub pica_sev_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles pica_sev_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub behavadapt_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles behavadapt_Text.GotFocus

        cusBehaviorCliScres.ActionOnBehavadapt_Text_GotFocus(sender, e)

    End Sub

    Private Sub intakstat_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles intakstat_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub rep_payee_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles rep_payee_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub DetDate_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles DetDate.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub detcode_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles detcode_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub SvcDate_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles SvcDate.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub AppDate_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles AppDate.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub provision_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles provision_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub classasuit_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles classasuit_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub lastplace_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles lastplace_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub volunteer_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles volunteer_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub visitor_rs_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles visitor_rs_Edit.GotFocus

        cusBehaviorCliScres.ActionOnVisitor_rs_Edit_GotFocus(sender, e)

    End Sub

    Private Sub religion_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles religion_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub relig_note_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles relig_note_Edit.GotFocus

        cusBehaviorCliScres.ActionOnRelig_note_Edit_GotFocus(sender, e)

    End Sub

    Private Sub dayplace_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles dayplace_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub resprior_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles resprior_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub resplace_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles resplace_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub namerele_Check_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles namerele_Check.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub legalcomp_Check_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles legalcomp_Check.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub photoclr_Check_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles photoclr_Check.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub dol_adjuca_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles dol_adjuca.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub treason_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles treason_Edit.GotFocus

        cusBehaviorCliScres.ActionOnTreason_Edit_GotFocus(sender, e)

    End Sub

    Private Sub TermDate_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles TermDate.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub discsum_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles discsum_Edit.GotFocus

        cusBehaviorCliScres.ActionOnDiscsum_Edit_GotFocus(sender, e)

    End Sub

    Private Sub DataGrid3_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid3.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub ComboBox1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles ComboBox1.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub ComboBox2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles ComboBox2.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub ComboBox3_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles ComboBox3.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub ComboBox4_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles ComboBox4.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub HTextBox1_TextChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles HTextBox1.TextChanged
        Try
            cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)
        Catch ex As Exception
            'no action taken
        End Try

    End Sub

    Private Sub HTextBox2_TextChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles HTextBox2.TextChanged
        Try
            cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)
        Catch ex As Exception
            ' no action taken
        End Try

    End Sub

    Private Sub HTextBox3_TextChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles HTextBox3.TextChanged
        Try
            cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)
        Catch ex As Exception
            'no action taken
        End Try

    End Sub

    Private Sub HTextBox4_TextChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles HTextBox4.TextChanged
        Try
            cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)
        Catch ex As Exception
            'no action taken
        End Try


    End Sub

    Private Sub Spinner1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Spinner1.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub Button3_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Button3.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub Spinner2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Spinner2.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub Button4_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Button4.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub DataGrid1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid1.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub g1_Insert_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1_Insert.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g1_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1_Edit.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g1_Delete_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1_Delete.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g1_Options_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1_Options.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g1_Custom_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1_Custom.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g1_OK_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1_OK.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g1_Cancel_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g1_Cancel.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub guardiantypecode_text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles guardiantypecode_text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub DateTimePicker2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles DateTimePicker2.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub relation_Pickfly_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles relation_Pickfly.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub contact_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles contact_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub fam_contacts_address_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles fam_contacts_address_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub fam_contacts_address2_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles fam_contacts_address2_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub fam_contacts_city_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles fam_contacts_city_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub fam_contacts_state_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles fam_contacts_state_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub fam_contacts_zip_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles fam_contacts_zip_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub guardian_Check_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles guardian_Check.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub emergency_Check_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles emergency_Check.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub nextofkin_Check_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles nextofkin_Check.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub grdntype_combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles grdntype_combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub DateTimePicker1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles DateTimePicker1.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub selseq_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles selseq_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub fam_contacts_ssn_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles fam_contacts_ssn_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub fam_contacts_dob_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles fam_contacts_dob_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub fam_contacts_hphone_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles fam_contacts_hphone_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub fam_contacts_wphone_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles fam_contacts_wphone_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub fam_contacts_pager_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles fam_contacts_pager_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub fam_contacts_cellphone_text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles fam_contacts_cellphone_text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub fam_contacts_email_text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles fam_contacts_email_text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub contact_method_combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles contact_method_combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub fam_contacts_notes_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles fam_contacts_notes_Edit.GotFocus

        cusBehaviorCliScres.ActionOnFam_contacts_notes_Edit_GotFocus(sender, e)

    End Sub

    Private Sub DataGrid4_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid4.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub g4_Insert_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g4_Insert.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g4_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g4_Edit.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g4_Delete_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g4_Delete.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g4_Options_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g4_Options.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g4_Custom_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g4_Custom.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g4_OK_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g4_OK.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g4_Cancel_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g4_Cancel.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub tmbr_role_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles tmbr_role_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub tmbr_address_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles tmbr_address_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub tmbr_address2_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles tmbr_address2_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub tmbr_city_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles tmbr_city_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub tmbr_state_combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles tmbr_state_combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub tmbr_zip_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles tmbr_zip_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub tmbr_phone_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles tmbr_phone_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub isp_Check1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles isp_Check1.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub DataGrid5_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid5.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g5_Insert_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g5_Insert.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g5_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g5_Edit.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g5_Delete_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g5_Delete.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g5_Options_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g5_Options.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g5_Custom_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g5_Custom.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g5_OK_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g5_OK.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g5_Cancel_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g5_Cancel.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub medicine_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles medicine_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub med_start_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles med_start.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub med_endd_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles med_endd.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub dosage_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles dosage_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub route_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles route_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub med_freq_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles med_freq_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub md_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles md_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub psych_Check_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles psych_Check.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub antidepres_check_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles antidepres_check.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub mdphone_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles mdphone_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub mdfax_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles mdfax_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub precount_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles precount_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub lastcount_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles lastcount_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub count_date_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles count_date.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub generic_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles generic_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub timeday_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles timeday_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub reason4_Edit_TextChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles reason4_Edit.TextChanged

        cusBehaviorCliScres.ActionOnReason4_Edit_TextChanged(sender, e)

    End Sub

    Private Sub seffects_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles seffects_Edit.GotFocus

        cusBehaviorCliScres.ActionOnSeffects_Edit_GotFocus(sender, e)

    End Sub

    Private Sub med_notes_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles med_notes_Edit.GotFocus

        cusBehaviorCliScres.ActionOnMed_notes_Edit_GotFocus(sender, e)

    End Sub

    Private Sub DataGrid7_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid7.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g7_Insert_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g7_Insert.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g7_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g7_Edit.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g7_Delete_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g7_Delete.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g7_Options_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g7_Options.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g7_Custom_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g7_Custom.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g7_OK_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g7_OK.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g7_Cancel_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g7_Cancel.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub objno_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles objno_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub progtitle_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles progtitle_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub resp_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles resp_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub location_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles location_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub time_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles time_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub sched_Spinner1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles sched_Spinner1.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub sched_Spinner2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles sched_Spinner2.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub mon_CheckBox1_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles mon_CheckBox1.CheckedChanged

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub tues_CheckBox2_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles tues_CheckBox2.CheckedChanged

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub wed_CheckBox3_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles wed_CheckBox3.CheckedChanged

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub thru_CheckBox4_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles thur_checkbox4.CheckedChanged

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub fri_CheckBox5_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles fri_CheckBox5.CheckedChanged

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub sat_CheckBox6_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles sat_CheckBox6.CheckedChanged

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub sun_CheckBox7_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles sun_CheckBox7.CheckedChanged

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub rmon_CheckBox8_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles rmon_CheckBox8.CheckedChanged

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub rtues_CheckBox9_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles rtues_CheckBox9.CheckedChanged

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub rwed_CheckBox10_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles rwed_CheckBox10.CheckedChanged

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub rthru_CheckBox11_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles rthur_CheckBox11.CheckedChanged

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub rfri_CheckBox12_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles rfri_CheckBox12.CheckedChanged

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub rsat_CheckBox13_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles rsat_CheckBox13.CheckedChanged

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub rsun_CheckBox14_CheckedChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles rsun_CheckBox14.CheckedChanged

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub do_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles do_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub do_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles do_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub record_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles record_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub record_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles record_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub DataGrid6_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid6.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g6_Insert_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g6_Insert.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g6_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g6_Edit.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g6_Delete_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g6_Delete.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g6_Options_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g6_Options.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g6_Custom_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g6_Custom.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g6_OK_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g6_OK.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
    Private Sub g6_Cancel_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles g6_Cancel.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub devicetype_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles devicetype_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub domain_Combo_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles domain_Combo.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub namenumber_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles namenumber_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub replacelife_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles replacelife_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub maintype_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles maintype_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub maintsched_Text_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles maintsched_Text.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub how2get1_Edit_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles how2get1_Edit.GotFocus

        cusBehaviorCliScres.ActionOnHow2get1_Edit_GotFocus(sender, e)

    End Sub

    Private Sub Combo3_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Combo3.GotFocus

        cusBehaviorCliScres.ActionDisableSpellChkr(sender, e)

    End Sub
End Class

