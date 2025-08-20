Public Class cntNursingCarePlanLib
    Friend WithEvents NursingCarePlanLibClass As PPSmain.cusBehaviorNursingCarePlanLib

    Public Sub SetReference(ByRef sender As cusBehaviorNursingCarePlanLib)
        NursingCarePlanLibClass = sender
    End Sub
End Class
