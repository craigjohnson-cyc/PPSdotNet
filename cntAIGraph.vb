Public Class cntAIGraph
    Friend WithEvents AIGraphClass As PPSmain.cusBehaviorAIGraph

    Public Sub SetReference(ByRef sender As cusBehaviorAIGraph)
        AIGraphClass = sender
    End Sub
End Class
