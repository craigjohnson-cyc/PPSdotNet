Public Class cntPurgery
    Friend WithEvents PurgeryClass As PPSmain.cusBehaviorPurgery

    Public Sub SetReference(ByRef sender As cusBehaviorPurgery)
        PurgeryClass = sender
    End Sub
End Class
