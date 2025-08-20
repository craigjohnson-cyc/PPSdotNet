Public Class cntExportBillClients
    Friend WithEvents ExportBillClientsClass As PPSmain.cusBehaviorExportBillClients

    Public Sub SetReference(ByRef sender As cusBehaviorExportBillClients)
        ExportBillClientsClass = sender
    End Sub
End Class
