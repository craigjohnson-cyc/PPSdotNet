Public Class cntDupLearn
    Friend WithEvents DupLearnClass As PPSmain.cusBehaviorDupLearn

    Public Sub SetReference(ByRef sender As cusBehaviorDupLearn)
        DupLearnClass = sender
    End Sub
End Class
