Public Class cntBillDefault
    Friend WithEvents BillDefaultsClass As PPSmain.cusBehaviorBillDefault

    Public Sub SetReference(ByRef sender As cusBehaviorBillDefault)
        BillDefaultsClass = sender
    End Sub

End Class
