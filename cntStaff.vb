Public Class cntStaff
    Friend WithEvents StaffClass As PPSmain.cusBehaviorStaff

    Public Sub SetReference(ByRef sender As cusBehaviorStaff)
        StaffClass = sender
    End Sub

End Class
