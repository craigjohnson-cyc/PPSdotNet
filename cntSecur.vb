Public Class cntSecur
    Friend WithEvents SecurClass As PPSmain.cusBehaviorSecur

    Public Sub SetReference(ByRef sender As cusBehaviorSecur)
        SecurClass = sender
    End Sub
End Class
