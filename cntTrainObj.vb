Public Class cntTrainObj
    Friend WithEvents TrainObjClass As PPSmain.cusBehaviorTrainObj

    Public Sub SetReference(ByRef sender As cusBehaviorTrainObj)
        TrainObjClass = sender
    End Sub
End Class
