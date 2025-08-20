Public Class cntAgencySet
    Friend WithEvents AgencySetClass As PPSmain.cusBehaviorAgencySet

    Public Sub SetReference(ByRef sender As cusBehaviorAgencySet)
        AgencySetClass = sender
    End Sub

End Class
