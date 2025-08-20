Public Class cntPickLister
    Friend WithEvents PickListerClass As PPSmain.cusBehaviorPickLister

    Public Sub SetReference(ByRef sender As cusBehaviorPickLister)
        PickListerClass = sender
    End Sub
End Class
