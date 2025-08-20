Public Class cntPlans
    Friend WithEvents PlansClass As PPSmain.cusBehaviorPlans

    Public Sub SetReference(ByRef sender As cusBehaviorPlans)
        PlansClass = sender
    End Sub
End Class
