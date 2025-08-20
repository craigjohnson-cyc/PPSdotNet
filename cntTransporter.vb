Public Class cntTransporter
    Friend WithEvents TransporterClass As PPSmain.cusBehaviorTransporter

    Public Sub SetReference(ByRef sender As cusBehaviorTransporter)
        TransporterClass = sender
    End Sub
End Class
