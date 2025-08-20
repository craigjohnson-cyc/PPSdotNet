Public Class cntGlobalSked
    Friend WithEvents GlobalSkedClass As PPSmain.cusBehaviorGlobalSked

    Public Sub SetReference(ByRef sender As cusBehaviorGlobalSked)
        GlobalSkedClass = sender
    End Sub

End Class
