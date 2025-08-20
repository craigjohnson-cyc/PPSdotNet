Public Class cntAssessLib
    Friend WithEvents AssessLibClass As PPSmain.cusBehaviorAssessLib

    Public Sub SetReference(ByRef sender As cusBehaviorAssessLib)
        AssessLibClass = sender
    End Sub
End Class
