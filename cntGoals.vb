Public Class cntGoals
    Friend WithEvents GoalsClass As PPSmain.cusBehaviorGoals

    Public Sub SetReference(ByRef sender As cusBehaviorGoals)
        GoalsClass = sender
    End Sub
End Class
