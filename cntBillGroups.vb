Public Class cntBillGroups
    Friend WithEvents BillGroupsClass As PPSmain.cusBehaviorBillGroups

    Public Sub SetReference(ByRef sender As cusBehaviorBillGroups)
        BillGroupsClass = sender
    End Sub

End Class
