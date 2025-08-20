Public Class cntNCPComponentLib
    Friend WithEvents NCPcomponentLibClass As PPSmain.cusBehaviorNCPComponentLib

    Public Sub SetReference(ByRef sender As cusBehaviorNCPComponentLib)
        NCPcomponentLibClass = sender
    End Sub
End Class
