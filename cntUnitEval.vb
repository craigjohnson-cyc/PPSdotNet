Public Class cntUnitEval
    Friend WithEvents UnitEvalClass As PPSmain.cusBehaviorUnitEval

    Public Sub SetReference(ByRef sender As cusBehaviorUnitEval)
        UnitEvalClass = sender
    End Sub

End Class
