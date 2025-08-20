Public Class cntBhvPlan
    Friend WithEvents BhvPlanClass As PPSmain.cusBehaviorBhvPlan

    Public Sub SetReference(ByRef sender As cusBehaviorBhvPlan)
        BhvPlanClass = sender
    End Sub
End Class
