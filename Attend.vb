Public Class Attend

    Friend WithEvents cusBehaviorAttend As cusBehaviorAttend

    Private Sub Attend_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load

        cusBehaviorAttend.ActionOnAttend_Load(sender, e)

    End Sub

    Private Sub Combo1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Combo1.GotFocus

        cusBehaviorAttend.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub Combo1_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Combo1.SelectedIndexChanged

        cusBehaviorAttend.ActionOnCombo1_SelectedIndexChanged(sender, e)

    End Sub

    Private Sub DateTimePicker1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles DateTimePicker1.GotFocus

        cusBehaviorAttend.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub DateTimePicker1_ValueChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles DateTimePicker1.ValueChanged

        cusBehaviorAttend.ActionOnDateTimePicker1_ValueChanged(sender, e)

    End Sub

    Private Sub DateTimePicker2_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles DateTimePicker2.GotFocus

        cusBehaviorAttend.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub DateTimePicker4_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles DateTimePicker4.GotFocus

        cusBehaviorAttend.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub DateTimePicker3_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles DateTimePicker3.GotFocus

        cusBehaviorAttend.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub DataGrid1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid1.GotFocus

        cusBehaviorAttend.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub Button1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles Button1.GotFocus

        cusBehaviorAttend.ActionDisableSpellChkr(sender, e)

    End Sub

    Private Sub NumericUpDown1_GotFocus(ByVal sender As Object, ByVal e As System.EventArgs) Handles NumericUpDown1.GotFocus

        cusBehaviorAttend.ActionDisableSpellChkr(sender, e)

    End Sub
End Class
