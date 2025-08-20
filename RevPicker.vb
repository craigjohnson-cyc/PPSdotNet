Public Class RevPicker

    Friend WithEvents cusBehaviorRevPicker As cusBehaviorRevPicker


    Private Sub RevPicker_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load

        cusBehaviorRevPicker.ActionOnRevPicker_Load(sender, e)

    End Sub

    Private Sub GraphSheet1_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles GraphSheet1.Load

        cusBehaviorRevPicker.ActionOnGraphSheet1_Load(sender, e)

    End Sub
End Class