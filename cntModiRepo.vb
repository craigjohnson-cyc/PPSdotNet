Public Class cntModiRepo
    Friend WithEvents ModiRepoClass As PPSmain.cusBehaviorModiRepo

    Public Sub SetReference(ByRef sender As cusBehaviorModiRepo)
        ModiRepoClass = sender
    End Sub
End Class
