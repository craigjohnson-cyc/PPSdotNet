Public Class RevGets

    Friend WithEvents cusBehaviorRevGets As cusBehaviorRevGets

    Private Sub RevGets_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load

        cusBehaviorRevGets.ActionOnRevGets_Load(sender, e)

    End Sub


    Private Sub ComboBox1_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles ComboBox1.SelectedIndexChanged

        cusBehaviorRevGets.ActionOnComboBox1_SelectedIndexChanged(sender, e)

    End Sub

    Private Sub DateTimePicker1_ValueChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles DateTimePicker1.ValueChanged

        cusBehaviorRevGets.ActionOnDateTimePicker1_ValueChanged(sender, e)

    End Sub

    Private Sub DateTimePicker2_ValueChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles DateTimePicker2.ValueChanged

        cusBehaviorRevGets.ActionOnDateTimePicker2_ValueChanged(sender, e)

    End Sub

    Private Sub Button1_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button1.Click

        cusBehaviorRevGets.ActionOnButton1_Click(sender, e)

    End Sub
    Private Sub Button2_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button2.Click

        cusBehaviorRevGets.ActionOnButton2_Click(sender, e)

    End Sub
End Class