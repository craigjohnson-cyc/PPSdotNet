Public Class cntReportScreen
    Friend WithEvents ReportScreenClass As PPSmain.cusBehaviorReportScreen

    Public Sub SetReference(ByRef sender As cusBehaviorReportScreen)
        ReportScreenClass = sender
    End Sub
End Class
