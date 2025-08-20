Public Class Reviews

    Friend WithEvents cusBehaviorReviews As cusBehaviorReviews

    Private Sub Reviews_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load

        cusBehaviorReviews.ActionOnReviews_Load(sender, e)

    End Sub

    Private Sub DataGrid1_CurrentCellChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles DataGrid1.CurrentCellChanged

        cusBehaviorReviews.ActionOnDataGrid1_CurrentCellChanged(sender, e)

    End Sub

    Private Sub g1_OK_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1_OK.Click

        cusBehaviorReviews.ActionOn_g1_OK_Click(sender, e)

    End Sub

    Private Sub g1_Insert_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles g1_Insert.Click

        cusBehaviorReviews.ActionOn_g1_Insert_Click(sender, e)

    End Sub
End Class
