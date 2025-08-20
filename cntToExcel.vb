Public Class cntToExcel
    Friend WithEvents ToExcelClass As PPSmain.cusBehaviorToExcel

    Public Sub SetReference(ByRef sender As cusBehaviorToExcel)
        ToExcelClass = sender
    End Sub
End Class
