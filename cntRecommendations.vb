Public Class cntRecommendations
    Friend WithEvents RecommendationsClass As PPSmain.cusBehaviorRecommendations

    Protected Overrides Sub OnPaint(ByVal e As System.Windows.Forms.PaintEventArgs)
        MyBase.OnPaint(e)

        'Add your custom paint code here
    End Sub
    Public Sub SetReference(ByRef sender As cusBehaviorRecommendations)
        RecommendationsClass = sender
    End Sub
End Class
