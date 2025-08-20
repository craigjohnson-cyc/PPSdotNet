Public Class cntFnotes
    Friend WithEvents FnotesClass As PPSmain.cusBehaviorFnotes

    Public Sub SetReference(ByRef sender As cusBehaviorFnotes)
        FnotesClass = sender
    End Sub
End Class
