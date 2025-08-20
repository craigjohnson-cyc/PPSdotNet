Public Class cntCensus
    Friend WithEvents CensusClass As PPSmain.cusBehaviorCensus

    Public Sub SetReference(ByRef sender As cusBehaviorCensus)
        CensusClass = sender
    End Sub
End Class
