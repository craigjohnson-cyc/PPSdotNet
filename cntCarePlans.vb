Public Class cntCarePlans
    Friend WithEvents CarePlansClass As PPSmain.cusBehaviorCarePlans

    Public Sub SetReference(ByRef sender As cusBehaviorCarePlans)
        CarePlansClass = sender
    End Sub
End Class
