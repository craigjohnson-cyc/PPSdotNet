Public Class cntBehavior
    Friend WithEvents BehaviorClass As PPSmain.cusBehaviorBehavior

    Public Sub SetReference(ByRef sender As cusBehaviorBehavior)
        BehaviorClass = sender
    End Sub
End Class
